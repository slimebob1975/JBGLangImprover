"""Model request admission and bounded retries shared by both review phases."""

import logging
import math
import os
import random
import threading
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime

import openai

try:
    from app.src.JBGReviewFailures import ReviewFailure, ReviewFailed, as_review_failure
except ModuleNotFoundError:
    from JBGReviewFailures import ReviewFailure, ReviewFailed, as_review_failure

# Explicit application retries: the SDK must not independently retry quota
# exhaustion, or retry a request after the other review phase signals stop.
MODEL_CALL_MAX_RETRIES = 4
SDK_MAX_RETRIES = 0
MAX_RETRY_AFTER_SECONDS = 120
DEFAULT_MAX_PARALLEL_MODEL_CALLS = 4

PERMANENT_JOB_ERRORS = frozenset({
    "openai_key_missing", "openai_model_missing", "openai_key_rejected",
    "openai_model_unavailable", "openai_quota",
})
TRANSIENT_ERRORS = frozenset({"openai_rate_limit", "openai_connection", "openai_unavailable"})


def max_parallel_model_calls() -> int:
    raw = os.getenv("JBG_MAX_PARALLEL_MODEL_CALLS", "")
    try:
        value = int(raw) if raw.strip() else DEFAULT_MAX_PARALLEL_MODEL_CALLS
    except ValueError:
        logging.getLogger(__name__).warning(
            "Invalid JBG_MAX_PARALLEL_MODEL_CALLS; using %s", DEFAULT_MAX_PARALLEL_MODEL_CALLS
        )
        value = DEFAULT_MAX_PARALLEL_MODEL_CALLS
    return max(1, value)


def create_openai_client(api_key: str):
    return openai.OpenAI(api_key=api_key, max_retries=SDK_MAX_RETRIES)


class ReviewSkipped(Exception):
    """The job stopped before this part admitted its first API attempt."""

    def __init__(self, failure: ReviewFailure):
        self.failure = failure
        super().__init__(failure.message)


@dataclass
class ReviewParts:
    """Track only nonempty parts requiring review; not proposal or token counts."""

    planned: set[int] = field(default_factory=set)
    outcomes: dict[int, str] = field(default_factory=dict)

    def mark(self, part: int, state: str):
        if part not in self.planned or part in self.outcomes or state not in {"completed", "failed", "skipped"}:
            raise ValueError("Invalid review part transition")
        self.outcomes[part] = state

    def skip_pending(self):
        for part in self.planned - self.outcomes.keys():
            self.mark(part, "skipped")

    def summary(self, attempts: int = 0) -> dict:
        counts = Counter(self.outcomes.values())
        return {
            "planned": len(self.planned),
            "completed": counts["completed"],
            "failed": counts["failed"],
            "skipped": counts["skipped"],
            "pending": len(self.planned) - len(self.outcomes),
            "attempts": attempts,
        }


def _default_retry_delay(retry_index: int) -> float:
    return min(0.5 * (2 ** retry_index), 8) * random.uniform(0.75, 1)


def retry_delay_seconds(exc: Exception, retry_index: int) -> float | None:
    """Return bounded backoff or a server-requested delay; never retry early.

    None means no retry. Inspect only standardized headers; never log them.
    """
    if isinstance(exc, openai.APIStatusError):
        headers = exc.response.headers
        if headers.get("x-should-retry", "").lower() == "false":
            return None
        delay = None
        for key, scale in (("retry-after-ms", 0.001), ("retry-after", 1)):
            raw = headers.get(key)
            if raw is None:
                continue
            try:
                value = float(raw) * scale
            except (TypeError, ValueError):
                if key != "retry-after":
                    continue
                try:
                    moment = parsedate_to_datetime(raw)
                    if moment.tzinfo is None:
                        moment = moment.replace(tzinfo=timezone.utc)
                    value = (moment - datetime.now(timezone.utc)).total_seconds()
                except (TypeError, ValueError, OverflowError, AttributeError):
                    continue
            if math.isfinite(value) and value > 0:
                delay = value
                break
        if delay is not None:
            return delay if delay <= MAX_RETRY_AFTER_SECONDS else None
    return _default_retry_delay(retry_index)


class ReviewControl:
    """Job-local gate across local/global calls, not shared across jobs.

    Each attempt is admitted under the same lock as the permanent stop.
    Already admitted (in-flight) attempts may finish; no retry or new
    admission occurs after the stop. Backoff sleeps are interruptible.
    """

    def __init__(self):
        self._lock = threading.Lock()
        self._stop = threading.Event()
        self._failure: ReviewFailure | None = None
        self._attempts: Counter = Counter()

    @property
    def stopped_by(self) -> ReviewFailure | None:
        with self._lock:
            return self._failure

    def attempts(self, phase: str) -> int:
        with self._lock:
            return self._attempts[phase]

    def stop_on(self, failure: ReviewFailure):
        if failure.code in PERMANENT_JOB_ERRORS:
            with self._lock:
                if self._failure is None:
                    self._failure = failure
                    self._stop.set()

    def call(self, operation, *, phase: str, logger, part: int | None = None):
        last_failure = None
        for retry_index in range(MODEL_CALL_MAX_RETRIES + 1):
            with self._lock:
                if self._failure is not None:
                    # If a previous attempt failed, this was an attempted part,
                    # not a skipped part, even if its next retry is cancelled.
                    if last_failure is not None:
                        raise ReviewFailed(last_failure)
                    raise ReviewSkipped(self._failure)
                self._attempts[phase] += 1
            try:
                return operation()
            except Exception as exc:
                failure = as_review_failure(exc, phase, "request", part)
                self.stop_on(failure)
                last_failure = failure
                retryable = failure.code in TRANSIENT_ERRORS or (
                    isinstance(exc, openai.APIStatusError) and exc.status_code == 409
                )
                if not retryable or retry_index >= MODEL_CALL_MAX_RETRIES or self.stopped_by is not None:
                    raise ReviewFailed(failure) from None
                delay = retry_delay_seconds(exc, retry_index)
                if delay is None:
                    raise ReviewFailed(failure) from None
                logger.warning("Model retry: phase=%s code=%s retry=%s", phase, failure.code, retry_index + 1)
            # Leave the exception scope before waiting; no raw payload logged.
            if self._stop.wait(delay):
                raise ReviewFailed(last_failure)
        raise AssertionError("Unreachable retry state")
