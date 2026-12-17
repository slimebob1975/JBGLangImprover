"""Public review details: fixed vocabulary, counts and catalogue-owned messages.

This is deliberately not the full (opt-in) diagnostic summary. No document,
prompt, filename, model, exception payload or provider header is copied.
"""
try:
    from app.src.JBGReviewFailures import FAILURES
    from app.src.JBGModelClient import PERMANENT_JOB_ERRORS
except ModuleNotFoundError:
    from JBGReviewFailures import FAILURES
    from JBGModelClient import PERMANENT_JOB_ERRORS

OUTCOMES = ("complete", "partial", "failed")
PHASES = ("local", "global", "job")
COUNT_KEYS = ("planned", "completed", "failed", "skipped", "pending", "attempts")
PHASE_STATES = ("complete", "partial", "failed", "skipped", "no_text", "unknown", "not_requested")


def safe_coverage(value):
    if not isinstance(value, dict):
        return None
    counts = {key: value.get(key) for key in COUNT_KEYS}
    if any(type(n) is not int or n < 0 or n > 2**31 - 1 for n in counts.values()):
        return None
    if counts["planned"] != sum(counts[k] for k in ("completed", "failed", "skipped", "pending")):
        return None
    return counts


def safe_reasons(rows):
    reasons = []
    seen = set()
    for row in rows if isinstance(rows, (list, tuple)) else ():
        if not isinstance(row, dict):
            continue
        phase, code = row.get("phase"), row.get("code")
        if phase not in PHASES or not isinstance(code, str) or code not in FAILURES:
            continue
        key = (phase, code)
        if key not in seen:
            reasons.append({"phase": phase, "code": code, "message": FAILURES[code][1]})
            seen.add(key)
    return reasons


def phase_details(coverage, *, failed=False, requested=True):
    counts = safe_coverage(coverage)
    if not requested:
        return {"state": "not_requested", "coverage": None}
    if counts is None:
        state = "failed" if failed else "unknown"
    elif failed and not counts["completed"]:
        state = "failed"
    elif failed or counts["failed"] or counts["skipped"] or counts["pending"]:
        state = ("partial" if counts["completed"] else
                 "failed" if counts["failed"] else
                 "skipped" if counts["skipped"] == counts["planned"] else "unknown")
    else:
        state = "complete" if counts["planned"] else "no_text"
    return {"state": state, "coverage": counts}


def build_review_details(summary):
    """Project a run summary; failure reasons are deduplicated across parts."""
    if not isinstance(summary, dict) or summary.get("review_outcome") not in OUTCOMES:
        return None
    global_findings = summary.get("global_findings") or {}
    local_failures = summary.get("local_failures") or []
    global_failures = global_findings.get("failures") or []
    rows = [summary.get("failure"), summary.get("stopped_by"), *local_failures, *global_failures]
    reasons = safe_reasons(rows)
    stop = [row for row in safe_reasons([summary.get("stopped_by")])
            if row["code"] in PERMANENT_JOB_ERRORS]
    global_failed = bool(global_failures or global_findings.get("errors"))
    if global_failed and not safe_reasons(global_failures):
        reasons = safe_reasons([*reasons, {"phase": "global", "code": "review_failed"}])
    return {
        "outcome": summary["review_outcome"],
        "local": phase_details(summary.get("local_review"), failed=bool(local_failures)),
        "global": phase_details(global_findings.get("coverage"), failed=global_failed,
                                requested=summary.get("global_review") is True),
        "reasons": reasons,
        "stopped_by": stop[0] if stop else None,
    }


def sanitize_review_details(value, outcome):
    """Validate persisted/in-memory details; never trust stored messages.

    Preserve the file/job's authoritative outcome even if details are missing.
    Invalid detail data is absent, never converted into a complete review.
    """
    if not isinstance(value, dict) or outcome not in OUTCOMES or value.get("outcome") != outcome:
        return None
    details = {"outcome": outcome}
    for phase in ("local", "global"):
        row = value.get(phase)
        if not isinstance(row, dict) or row.get("state") not in PHASE_STATES:
            return None
        coverage = row.get("coverage")
        counts = safe_coverage(coverage)
        if coverage is not None and counts is None:
            return None
        state = row["state"]
        if state == "not_requested" and (phase == "local" or counts is not None):
            return None
        if state in ("complete", "no_text", "partial", "skipped") and counts is None:
            return None
        if counts is not None:
            derived = phase_details(counts, failed=state in ("failed", "partial"))["state"]
            if derived != state:
                return None
        if outcome == "complete" and state in ("failed", "partial", "skipped"):
            return None
        details[phase] = {"state": state, "coverage": counts}
    details["reasons"] = safe_reasons(value.get("reasons"))
    stop = [row for row in safe_reasons([value.get("stopped_by")])
            if row["code"] in PERMANENT_JOB_ERRORS]
    if stop and stop[0] not in details["reasons"]:
        details["reasons"].append(stop[0])
    details["stopped_by"] = stop[0] if stop else None
    if outcome == "complete" and details["reasons"]:
        return None
    if outcome == "partial" and all(details[phase]["state"] in ("complete", "no_text", "not_requested")
                                    for phase in ("local", "global")):
        return None
    return details
