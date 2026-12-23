"""Metadata-only validation at the web upload boundary; no inference."""

import asyncio
import re

import openai

from app.src.JBGReviewFailures import FAILURES as _FAILURES, classify_openai_failure as _classify_openai_failure

PREFLIGHT_TIMEOUT_SECONDS = 10

# Keep the preflight-only codes stable: the browser unlocks the form only for
# these confirmed no-job responses, not for failures during a running job.
FAILURES = {code: _FAILURES[code] for code in (
    "openai_key_missing", "openai_model_missing", "openai_key_rejected",
    "openai_model_unavailable", "openai_quota", "openai_rate_limit",
    "openai_connection", "openai_unavailable", "openai_check_failed",
    "upload_file_invalid", "upload_settings_invalid", "upload_form_invalid",
    "upload_prompt_invalid", "upload_prompt_stale", "upload_unavailable",
)}

def classify_openai_failure(exc: Exception) -> str:
    # Preserve the 10A upload contract, including unknown/rejected requests.
    return _classify_openai_failure(exc, preflight=True)


def validate_model_settings(api_key: str, model: str) -> str | None:
    if not api_key.strip():
        return "openai_key_missing"
    if not model.strip():
        return "openai_model_missing"
    # The identifier is a single API path segment (fine-tuned IDs may
    # include colons). Do not ask a remote service about invalid input.
    if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._:-]*", model):
        return "upload_settings_invalid"
    return None


async def check_openai_model(api_key: str, model: str) -> str | None:
    """Return a failure code or None; metadata access is not inference access.

    Use a dedicated short-lived asynchronous client with no SDK retries and
    a total deadline. The caller never passes documents, prompts or jobs.
    """
    failure = validate_model_settings(api_key, model)
    if failure:
        return failure
    try:
        async with asyncio.timeout(PREFLIGHT_TIMEOUT_SECONDS):
            async with openai.AsyncOpenAI(
                api_key=api_key, max_retries=0, timeout=PREFLIGHT_TIMEOUT_SECONDS,
            ) as client:
                await client.models.retrieve(model)
    except Exception as exc:
        # Do not log exc, its traceback, request, response or body.
        return classify_openai_failure(exc)
    return None
