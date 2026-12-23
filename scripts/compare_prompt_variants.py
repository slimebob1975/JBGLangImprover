"""Opt-in live comparison of the frozen 1.2.5 prompt and two 1.2.6 defaults.

Default is a dry-run plan, never a model request. Run only on approved,
non-sensitive DOCX inputs. All three use the current rendering pipeline;
this isolates prompt differences, not old-vs-new deployment performance.
"""
import argparse
import asyncio
from dataclasses import dataclass
import getpass
import hashlib
import json
import logging
import math
import os
from pathlib import Path
import shutil
import sys
import tempfile
import time
import warnings
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from app.src.JBGBuildInfo import get_build_info
from app.src.JBGEditLevel import build_local_prompt
from app.src.JBGModelAssessment import assessment_prompt
from app.src.JBGOpenAIPreflight import check_openai_model
from app.src.JBGPromptPolicy import load_prompt_catalog, resolve_review_prompt
from app.src.JBGLanguageImprover import JBGLanguageImprover

BASELINE = ROOT / "tests" / "fixtures" / "local_prompt_baseline_1_2_5.txt"


@dataclass(frozen=True)
class Variant:
    key: str
    policy: str
    metadata: dict


def sha256_file(path):
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def validate_inputs(documents, output):
    if not 3 <= len(documents) <= 5 or len(set(documents)) != len(documents):
        raise ValueError("Provide 3–5 distinct DOCX files.")
    if output.exists() or output.is_relative_to(ROOT):
        raise ValueError("Output directory must be new and outside the repository.")
    hashes = []
    for path in documents:
        if path.suffix.lower() != ".docx" or not path.is_file():
            raise ValueError("All inputs must be existing DOCX files.")
        with ZipFile(path) as archive:
            if "word/document.xml" not in archive.namelist() or archive.testzip() is not None:
                raise ValueError("An input is not a complete DOCX package.")
        hashes.append(sha256_file(path))
    if len(set(hashes)) != len(hashes):
        raise ValueError("The inputs must contain distinct documents, not duplicate copies.")
    return hashes


def variants(level):
    catalog = load_prompt_catalog()
    result = [Variant("old_iaf_125", BASELINE.read_text(encoding="utf-8").strip(), {})]
    for key in ("iaf_standard", "kommunikator_klarsprak"):
        selected = resolve_review_prompt(catalog, key, None, level)
        result.append(Variant(key, selected.prompt_policy, {
            "prompt_id": selected.variant.id, "prompt_label": selected.variant.label,
            "prompt_version": selected.variant.version,
            "prompt_policy_version": selected.policy_version,
            "prompt_customized": False,
        }))
    return result


def build_plan(hashes, choices, *, model, level, temperature, repeats, mode):
    # Rotate starting order across documents and replicates to reduce order
    # effects. Run sequentially, with one active model call at a time.
    rows = []
    for doc_index, digest in enumerate(hashes):
        for replicate in range(repeats):
            offset = (doc_index + replicate) % len(choices)
            for choice in choices[offset:] + choices[:offset]:
                rows.append({"document": doc_index + 1, "source_sha256": digest,
                             "repeat": replicate + 1, "variant": choice.key,
                             "status": "pending"})
    policies = {}
    for choice in choices:
        full = build_local_prompt(choice.policy, level) + assessment_prompt()
        policies[choice.key] = {
            "system_prompt_sha256": hashlib.sha256(full.encode("utf-8")).hexdigest(),
            **choice.metadata,
        }
    return {
        "schema_version": 1, "comparison": "prompt_only_current_pipeline",
        "build": get_build_info(),
        "settings": {"model": model, "edit_level": level, "temperature": temperature,
                     "repeats": repeats, "docx_mode": mode, "global_review": False,
                     "include_motivations": True, "include_about_section": True,
                     "compute_readability": True, "max_parallel_model_calls": 1},
        "policies": policies, "runs": rows,
    }


def write_json(path, data):
    # Write a complete manifest or summary, not a partially updated JSON file.
    fresh = path.with_suffix(path.suffix + ".tmp")
    fresh.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    fresh.replace(path)


def run_case(document, case, choice, settings, key, directory):
    directory.mkdir(parents=True, exist_ok=False)
    logger = logging.Logger("prompt-variant-comparison")
    logger.addHandler(logging.NullHandler())
    started = time.monotonic()
    with tempfile.TemporaryDirectory(prefix="jbg-prompt-comparison-") as tmp:
        source = Path(tmp) / "source.docx"
        shutil.copyfile(document, source)
        if sha256_file(source) != case["source_sha256"]:
            raise ValueError("An input changed since the comparison was planned.")
        improver = JBGLanguageImprover(
            input_path=str(source), api_key=key, model=settings["model"],
            prompt_policy=choice.policy, temperature=settings["temperature"],
            include_motivations=True, logger=logger, save_intermediate_json=False,
            docx_mode=settings["docx_mode"], global_review=False, include_about_section=True,
            compute_readability=True, edit_level=settings["edit_level"], **choice.metadata)
        output = directory / "result.docx"
        try:
            improver.run(output_path=str(output))
            outcome = improver.run_summary.review_outcome
            if outcome not in ("complete", "partial"):
                raise ValueError("No deliverable review.")
            with ZipFile(output) as archive:
                if archive.testzip() is not None or "word/document.xml" not in archive.namelist():
                    raise ValueError("Incomplete result.")
        except Exception:
            outcome = "failed"
            # Never advertise a questionable result package as a valid file.
            if output.exists():
                output.unlink()
        summary = improver.run_summary.to_dict()
        summary["comparison_result_status"] = outcome
        write_json(directory / "summary.json", summary)
        return {
            "status": outcome,
            "elapsed_seconds": round(time.monotonic() - started, 3),
            "local_suggestions": summary["local_suggestions"],
            "local_review": summary["local_review"], "usage": summary["usage"],
            "quality_guards": summary["quality_guards"], "error_code": summary["error_code"],
        }


def run_plan(plan, documents, choices, key, output):
    output.mkdir(parents=True, exist_ok=False)
    manifest = output / "comparison.json"
    write_json(manifest, plan)
    by_key = {v.key: v for v in choices}
    for index, row in enumerate(plan["runs"], start=1):
        relative = f"doc_{row['document']:02d}/repeat_{row['repeat']:02d}/{row['variant']}"
        row["directory"] = relative
        row["status"] = "running"
        write_json(manifest, plan)
        print(f"{index}/{len(plan['runs'])}: {relative}", flush=True)
        try:
            row.update(run_case(documents[row["document"] - 1], row, by_key[row["variant"]],
                                plan["settings"], key, output / relative))
        except Exception:
            row["status"] = "failed"  # No raw exception or request details.
        write_json(manifest, plan)
        if row["status"] != "complete":
            print("Stopped after incomplete/failed review. Inspect comparison.json; remaining runs are pending.")
            return 1
    print("All requested reviews completed. Inspect Word results and comparison.json.")
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--document", action="append", required=True, help="Repeat 3–5 times")
    parser.add_argument("--output-dir", required=True, help="New directory outside the repository")
    parser.add_argument("--model", required=True, help="Identical model ID for all runs")
    parser.add_argument("--level", type=int, default=70, metavar="1–100")
    parser.add_argument("--temperature", type=float, default=0.0)
    parser.add_argument("--repeats", type=int, default=2, choices=(2, 3))
    parser.add_argument("--mode", default="tracked", choices=("tracked", "simple"))
    parser.add_argument("--run", action="store_true", help="Opt in to real model calls and costs")
    parser.add_argument("--confirm-non-sensitive", action="store_true",
                        help="Confirm authorization to transmit these non-sensitive documents")
    args = parser.parse_args(argv)
    if not args.model.strip() or not math.isfinite(args.temperature) or not 0 <= args.temperature <= 2:
        parser.error("Provide a model ID and temperature between 0 and 2.")
    if not 1 <= args.level <= 100:
        parser.error("Level must be between 1 and 100.")
    if args.run and not args.confirm_non_sensitive:
        parser.error("--run requires --confirm-non-sensitive.")
    documents = [Path(path).resolve() for path in args.document]
    output = Path(args.output_dir).resolve()
    try:
        hashes = validate_inputs(documents, output)
        choices = variants(args.level)
        plan = build_plan(hashes, choices, model=args.model.strip(), level=args.level,
                          temperature=args.temperature, repeats=args.repeats, mode=args.mode)
    except Exception:
        parser.error("Invalid input, output directory or prompt catalog. Provide 3–5 distinct valid DOCX files and a new directory outside the repository.")
    print(json.dumps(plan, ensure_ascii=False, indent=2))
    if not args.run:
        print("Dry run: no files written, API key requested or model calls made.")
        return 0

    print(f"Live comparison: {len(plan['runs'])} reviews; each may contain multiple billable model calls.")
    # No key on the command line or in the saved plan. Avoid echo fallback
    # when a terminal is unavailable; an existing environment key is allowed.
    key = os.environ.get("OPENAI_API_KEY", "").strip()
    if not key:
        if not sys.stdin.isatty():
            parser.error("Use an interactive terminal or a process-local OPENAI_API_KEY.")
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("error", getpass.GetPassWarning)
                key = getpass.getpass("OpenAI API key (hidden): ").strip()
        except getpass.GetPassWarning:
            parser.error("A hidden key prompt is unavailable; use a process-local OPENAI_API_KEY.")
    if not key:
        parser.error("API key missing.")
    failure = asyncio.run(check_openai_model(key, args.model.strip()))
    if failure:
        print(f"Model metadata preflight rejected the request ({failure}); no review performed.")
        return 1

    # Process-local settings only; no debug document/text capture or output
    # beside the original inputs. This deliberately does not start the web app.
    os.environ.update({
        "JBG_KEEP_DEBUG_DATA": "0", "JBG_WORDLEVEL_CAPTURE_PATH": "",
        "JBG_SUGGESTION_SPLIT_DRY_RUN": "0", "JBG_SUGGESTION_SPLIT_SHADOW": "0",
        "JBG_MAX_PARALLEL_MODEL_CALLS": "1",
    })
    return run_plan(plan, documents, choices, key, output)


if __name__ == "__main__":
    raise SystemExit(main())
