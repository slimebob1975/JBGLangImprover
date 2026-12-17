"""Metadata-only validation at the web upload boundary; no inference."""

import asyncio
import re

import openai

PREFLIGHT_TIMEOUT_SECONDS = 10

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
    "upload_file_invalid": (400, "Välj en giltig Word-fil (.docx)."),
    "upload_settings_invalid": (400, "Kontrollera inställningarna för granskningen."),
    "upload_form_invalid": (422, "Kontrollera filen och inställningarna för granskningen."),
    "upload_prompt_invalid": (400, "Instruktionen innehåller otillåtna markörer. Kontrollera instruktionen."),
    "upload_unavailable": (503, "Tjänsten kan inte förbereda språkgranskningen just nu. Försök igen senare."),
}


def classify_openai_failure(exc: Exception) -> str:
    """Map SDK failures to a fixed code; do not inspect arbitrary error text."""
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
    return "openai_check_failed"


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
