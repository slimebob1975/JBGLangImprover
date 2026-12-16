"""Text-free, per-proposal planning and rendering diagnostics.

The index is one-based in the accepted suggestions list (not execution order).
Do not include proposal text, motivation, raw exceptions, or XML in outcomes.
"""


class ProposalFailure(ValueError):
    """An existing safety/lookup failure with a stable diagnostic reason."""

    def __init__(self, reason_code: str, message: str, unsafe_span_elements=()):
        super().__init__(message)
        self.reason_code = reason_code
        self.unsafe_span_elements = tuple(unsafe_span_elements)


def failure_reason(error: Exception, default: str) -> str:
    return error.reason_code if isinstance(error, ProposalFailure) else default


def unsafe_span_elements(error: Exception) -> tuple[str, ...]:
    return error.unsafe_span_elements if isinstance(error, ProposalFailure) else ()


def log_skipped_proposal(logger, index, element_type, element_id, stage, reason, footnote_id=None, unsafe_elements=()):
    logger.warning(
        "Proposal skipped: proposal_index=%s element_type=%s element_id=%s footnote_id=%s "
        "stage=%s reason=%s unsafe_span_elements=%s",
        index, element_type, element_id, footnote_id, stage, reason,
        ",".join(unsafe_elements),
    )
