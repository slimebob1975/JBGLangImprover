"""Fixed error messages and structured, payload-free review failures.

Never persist upstream exception text, request/response data or tracebacks
in the failure contract, even when diagnostic retention is enabled.
"""
from dataclasses import dataclass

import openai


# Stable application-owned codes. Never expose the upstream error body,
# model response, user-supplied values, credentials or exception text.
FAILURES = {
    "openai_key_missing": (400, "Ange en OpenAI API-nyckel."),
    "openai_model_missing": (400, "Välj en språkmodell."),
    "openai_key_rejected": (400, "OpenAI godkände inte API-nyckeln. Kontrollera nyckeln."),
    "openai_model_unavailable": (400, "OpenAI gav inte åtkomst till vald modell eller modellinformationen. Kontrollera nyckelns behörighet eller välj en annan modell."),
    "openai_quota": (429, "OpenAI-kontots tillgängliga kvot är förbrukad. Kontrollera fakturering och budget."),
    "openai_rate_limit": (429, "OpenAI begränsar antalet anrop just nu. Försök igen om en stund."),
    "openai_connection": (503, "Kunde inte nå OpenAI i tid. Försök igen om en stund."),
    "openai_unavailable": (503, "OpenAI är tillfälligt otillgängligt. Försök igen om en stund."),
    "openai_check_failed": (503, "Kunde inte kontrollera API-nyckeln och modellen. Kontrollera inställningarna och försök igen."),
    "openai_request_rejected": (400, "OpenAI avvisade anropet. Kontrollera vald modell och granskningsinställningar."),
    "openai_request_failed": (503, "Ett oväntat fel uppstod vid anropet till OpenAI."),
    "model_response_invalid": (502, "Språkmodellen gav inte ett fullständigt, giltigt svar."),
    "review_failed": (500, "Ett tekniskt fel uppstod vid språkgranskningen."),
    "result_file_missing": (500, "Resultatfilen saknas. Ingen fil kan hämtas."),
    "partial_notice_failed": (500, "Delresultatets varning kunde inte läggas till. Ingen resultatfil lämnas ut."),
    "result_write_failed": (500, "Resultatfilen kunde inte sparas."),
    "upload_file_invalid": (400, "Välj en giltig Word-fil (.docx)."),
    "upload_settings_invalid": (400, "Kontrollera inställningarna för granskningen."),
    "upload_form_invalid": (422, "Kontrollera filen och inställningarna för granskningen."),
    "upload_prompt_stale": (400, "Promptkatalogen har ändrats. Ladda om sidan innan du startar granskningen."),
    "upload_prompt_invalid": (400, "Promptvalet eller instruktionen är ogiltig. Kontrollera valet, längden (högst 12 000 tecken) och eventuella otillåtna markörer."),
    "upload_unavailable": (503, "Tjänsten kan inte förbereda språkgranskningen just nu. Försök igen senare."),
}


def classify_openai_failure(exc: Exception, *, preflight: bool = False) -> str:
    """Only inspect the SDK exception type, HTTP status and fixed quota code."""
    if isinstance(exc, (TimeoutError, openai.APIConnectionError)):
        return "openai_connection"
    if isinstance(exc, openai.APIStatusError):
        status = exc.status_code
        if status == 401:
            return "openai_key_rejected"
        if status in (403, 404):
            return "openai_model_unavailable"
        if status == 429:
            return "openai_quota" if exc.code == "insufficient_quota" else "openai_rate_limit"
        if status == 408:
            return "openai_connection"
        if 500 <= status <= 599:
            return "openai_unavailable"
        if 400 <= status <= 499 and not preflight:
            return "openai_request_rejected"
    return "openai_check_failed" if preflight else "openai_request_failed"


@dataclass(frozen=True)
class ReviewFailure:
    code: str
    phase: str
    stage: str
    part: int | None = None

    def __post_init__(self):
        # A failure cannot be constructed from arbitrary upstream text.
        if self.code not in FAILURES or self.phase not in {"local", "global", "job"}:
            raise ValueError("Invalid review failure code or phase")
        if self.stage not in {"client", "request", "response", "pipeline", "result"}:
            raise ValueError("Invalid review failure stage")
        if self.part is not None and (type(self.part) is not int or self.part < 1):
            raise ValueError("Invalid review failure part")

    @property
    def message(self) -> str:
        return FAILURES[self.code][1]

    def to_dict(self) -> dict:
        return {"code": self.code, "message": self.message, "phase": self.phase,
                "stage": self.stage, "part": self.part}

    def log(self, logger) -> None:
        logger.error("Review failure: phase=%s stage=%s part=%s code=%s",
                     self.phase, self.stage, self.part, self.code)


class ReviewFailed(Exception):
    """Terminal or per-request failure with a safe message and no upstream payload."""

    def __init__(self, failure: ReviewFailure):
        self.failure = failure
        super().__init__(failure.message)


def model_credentials_failure(api_key: str, model: str, phase: str) -> ReviewFailure | None:
    # Applies only on actual model-call paths, not to offline replay.
    if not (api_key or "").strip():
        return ReviewFailure("openai_key_missing", phase, "client")
    if not (model or "").strip():
        return ReviewFailure("openai_model_missing", phase, "client")
    return None


def as_review_failure(exc: Exception, phase: str, stage: str, part: int | None = None) -> ReviewFailure:
    if isinstance(exc, ReviewFailed):
        failure = exc.failure
        return ReviewFailure(failure.code, failure.phase, failure.stage,
                             part if failure.part is None else failure.part)
    if stage == "response":
        code = "model_response_invalid"
    elif stage == "result":
        code = "result_write_failed"
    elif stage == "pipeline":
        code = "review_failed"
    else:
        code = classify_openai_failure(exc)
    return ReviewFailure(code, phase, stage, part)


def response_text(response, phase: str) -> str:
    """Missing, refused or truncated model responses are not empty findings."""
    try:
        choice = response.choices[0]
        message = choice.message
        content = message.content
        if (not isinstance(content, str) or not content.strip()
                or getattr(message, "refusal", None)
                or getattr(choice, "finish_reason", None) not in (None, "stop")):
            raise ValueError("Incomplete model response")
    except Exception:
        raise ReviewFailed(ReviewFailure("model_response_invalid", phase, "response")) from None
    return content
