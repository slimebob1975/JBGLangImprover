"""
Global granskning på dokumentnivå (Fas 3).

Flöde:
1. build_outline(): kompakt disposition av brödtexten i läsordning
   (id, rubriknivå, text). Sidhuvuden, sidfötter och fotnoter ingår inte.
2. En modellanrop per del. Normalt är hela dokumentet en del; mycket långa
   dokument delas vid rubriker på översta nivån.
3. Varje iakttagelse valideras mot strukturen: kända id, citatet måste finnas
   i texten, kategorin måste stödjas. Underkända iakttagelser sparas med skäl.

Iakttagelserna ändrar inte texten. De renderas som Word-kommentarer av
GlobalFindingsRenderer.
"""

import json
import os
import re
import time
from dataclasses import dataclass, field, asdict
from typing import Any, Optional

import openai

try:
    from app.src.JBGModelClient import create_openai_client, ReviewControl, ReviewParts, ReviewSkipped
    from app.src.JBGReviewFailures import (ReviewFailed, ReviewFailure, as_review_failure,
                                               model_credentials_failure, response_text)
    from app.src.JBGReadabilityMetrics import is_caption, is_section_heading
except ModuleNotFoundError:
    from JBGModelClient import create_openai_client, ReviewControl, ReviewParts, ReviewSkipped
    from JBGReviewFailures import (ReviewFailed, ReviewFailure, as_review_failure,
                                               model_credentials_failure, response_text)
    from JBGReadabilityMetrics import is_caption, is_section_heading


# Kategorier som koden kan hantera, med den etikett som inleder kommentaren
# i Word. En kategori läggs till här när policyn och renderingen stödjer den,
# t.ex. "inconsistency": "Inkonsekvent påstående".
GLOBAL_CATEGORIES = {
    "repetition": "Onödig upprepning",
    "inconsistency": "Inkonsekvent påstående",
    "error": "Troligt fel",
    "disposition": "Förslag om disposition",
    "heading": "Förslag om rubrik",
    "conclusion": "Slutsats som behöver stöd",
}

# Typiska platshållare som ska fyllas i före publicering. En sådan är aldrig en
# mallkonvention, så den får rapporteras som troligt fel även på omslaget.
PLACEHOLDER_RE = re.compile(
    r"\bX{2,}\b|\bÅ{4}\b|\bD{2}\b|\b20[xX]{2}\b|\[[^\[\]]{2,}\]|\bTODO\b|(?i:börja skriva här)"
)

# Kategorier vars kommentar alltid sitter på en rubrik.
HEADING_ANCHOR_CATEGORIES = {"disposition", "heading"}

# Högsta antal godkända iakttagelser per kategori. Förslag om disposition och
# rubriker hålls få, så att kommentarerna inte uppfattas som ett omdöme.
MAX_PER_CATEGORY = {
    "repetition": 10,
    "inconsistency": 10,
    "error": 10,
    "disposition": 5,
    "heading": 5,
    "conclusion": 5,
}

# Minsta antal ställen per kategori. Upprepningar och motsägelser kräver
# två ställen; ett troligt fel kan finnas på ett enda.
MIN_LOCATIONS = {
    "repetition": 2,
    "inconsistency": 2,
    "error": 1,
    "disposition": 1,
    "heading": 1,
    "conclusion": 1,
}

# Kategorier där det motstridiga stället måste citeras och kontrolleras.
CATEGORIES_REQUIRING_RELATED_QUOTE = {"inconsistency"}

OUTLINE_TYPES = ("paragraph", "table_cell", "textbox")
# Platshållare för automatiskt genererat innehåll visas i dispositionen, så att
# en rubrik ovanför en innehållsförteckning inte ser tom ut, men kan aldrig
# vara ankare eller del av en iakttagelse.
GENERATED_TYPE = "generated"
MAX_OUTLINE_CHARS_PER_PART = 240_000     # ca 60 000 tokens
MAX_FINDINGS = 20
MAX_QUOTE_CHARS = 300                    # policyn ber om 150; viss marginal
MIN_QUOTE_FRAGMENT_CHARS = 15            # minst en del av ett citat med "…" så här lång
_ELLIPSIS_RE = re.compile(r"\s*(?:\.{3,}|…)\s*")

DEFAULT_POLICY_PATH = os.path.join(
    os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))),
    "policy", "global_prompt_policy.md",
)

_MARKERS = ("<!-- START_LOCKED -->", "<!-- END_LOCKED -->",
            "<!-- START_EDITABLE -->", "<!-- END_EDITABLE -->")


# ============================================================================
# Datamodeller
# ============================================================================

@dataclass
class GlobalFinding:
    category: str
    element_ids: list[str]
    quote: str
    description: str
    proposal: str = ""
    part: int = 1
    related_quote: str = ""   # citat ur element_ids[1], om modellen angav ett
    proposed_order: list[str] = field(default_factory=list)   # rubriktexter (disposition)

    @property
    def label(self) -> str:
        return GLOBAL_CATEGORIES.get(self.category, self.category)


@dataclass
class RejectedFinding:
    reason: str
    raw: dict


@dataclass
class GlobalReviewResult:
    parts: int = 0
    raw_count: int = 0
    findings: list[GlobalFinding] = field(default_factory=list)
    rejected: list[RejectedFinding] = field(default_factory=list)
    failures: list[ReviewFailure] = field(default_factory=list)
    coverage: dict = field(default_factory=dict)

    @property
    def errors(self) -> list[str]:
        # Keep the existing summary key for readers (including the About section).
        return [failure.message for failure in self.failures]

    def by_category(self) -> dict[str, int]:
        counts: dict[str, int] = {}
        for finding in self.findings:
            counts[finding.category] = counts.get(finding.category, 0) + 1
        return counts

    def summary(self) -> dict:
        return {
            "parts": self.parts,
            "raw": self.raw_count,
            "accepted": len(self.findings),
            "rejected": len(self.rejected),
            "by_category": self.by_category(),
            "errors": self.errors,
            "failures": [failure.to_dict() for failure in self.failures],
            "coverage": self.coverage,
        }

    def to_dict(self) -> dict:
        return {
            "summary": self.summary(),
            "findings": [asdict(f) for f in self.findings],
            "rejected": [asdict(r) for r in self.rejected],
        }

    def save(self, path: str) -> str:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.to_dict(), f, indent=2, ensure_ascii=False)
        return path


# ============================================================================
# Policy
# ============================================================================

def load_global_policy(path: str = DEFAULT_POLICY_PATH) -> str:
    with open(path, encoding="utf-8") as f:
        content = f.read()
    for marker in _MARKERS:
        content = content.replace(marker, "")
    return content.strip()


# ============================================================================
# Disposition
# ============================================================================

def build_outline(structure: dict) -> list[dict]:
    """Brödtextens element i läsordning: {"id", "h"?, "t"}."""
    elements = [
        e for e in structure.get("elements", [])
        if e.get("type") in OUTLINE_TYPES + (GENERATED_TYPE,) and (e.get("text") or "").strip()
    ]
    # Element utan doc_order (äldre strukturfiler) behåller sin ordning sist.
    elements.sort(key=lambda e: (e.get("doc_order") is None, e.get("doc_order") or 0))

    outline = []
    for element in elements:
        row = {"id": element["element_id"]}
        level = element.get("heading_level")
        if level is not None and level >= 1:
            row["h"] = level
        row["t"] = " ".join((element.get("text") or "").split())
        outline.append(row)
    return outline


def split_outline(structure: dict, outline: list[dict], max_chars: int = MAX_OUTLINE_CHARS_PER_PART) -> list[list[dict]]:
    """
    Delar dispositionen vid avsnittsrubriker på översta nivån så att varje del
    ryms inom max_chars. Ett avsnitt som ensamt är för stort delas vid element.
    """
    def size(rows):
        return sum(len(json.dumps(r, ensure_ascii=False)) + 1 for r in rows)

    if size(outline) <= max_chars:
        return [outline]

    by_id = {e["element_id"]: e for e in structure.get("elements", [])}
    levels = [by_id[r["id"]]["heading_level"] for r in outline
              if r["id"] in by_id and is_section_heading(by_id[r["id"]])]
    top = min(levels) if levels else None

    sections: list[list[dict]] = [[]]
    for row in outline:
        element = by_id.get(row["id"], {})
        if top is not None and is_section_heading(element) and element.get("heading_level") == top and sections[-1]:
            sections.append([])
        sections[-1].append(row)

    parts: list[list[dict]] = [[]]
    for section in sections:
        if parts[-1] and size(parts[-1]) + size(section) > max_chars:
            parts.append([])
        if size(section) > max_chars:
            for row in section:
                if parts[-1] and size(parts[-1]) + size([row]) > max_chars:
                    parts.append([])
                parts[-1].append(row)
        else:
            parts[-1].extend(section)
    return [p for p in parts if p]


# ============================================================================
# Analysator
# ============================================================================

class JBGGlobalAnalyzerAI:
    def __init__(
        self,
        api_key: str,
        model: str,
        temperature: float,
        logger,
        policy: Optional[str] = None,
        usage_tracker=None,
        progress_callback=None,
        max_chars_per_part: int = MAX_OUTLINE_CHARS_PER_PART,
        review_control=None,
    ):
        self.api_key = api_key
        self.model = model
        self.temperature = temperature
        self.logger = logger
        self.policy = policy if policy is not None else load_global_policy()
        self.usage_tracker = usage_tracker
        self.progress_callback = progress_callback
        self.max_chars_per_part = max_chars_per_part
        self._owns_review_control = review_control is None
        self.review_control = review_control if review_control is not None else ReviewControl()

    # ------------------------------------------------------------------
    # Publikt API
    # ------------------------------------------------------------------

    def analyze(self, structure: dict) -> GlobalReviewResult:
        if self._owns_review_control:
            self.review_control = ReviewControl()
        result = GlobalReviewResult()
        coverage = ReviewParts()
        result.coverage = coverage.summary()
        outline = build_outline(structure)
        if not outline:
            self.logger.info("Global review: no body text to analyze")
            return result

        parts = split_outline(structure, outline, self.max_chars_per_part)
        result.parts = len(parts)
        coverage = ReviewParts(set(range(1, len(parts) + 1)))
        if self.review_control.stopped_by is not None:
            coverage.skip_pending()
            result.coverage = coverage.summary()
            return result
        if len(parts) > 1:
            self.logger.warning(
                f"Global review: document split into {len(parts)} parts; "
                "repetitions across parts may be missed"
            )

        failure = model_credentials_failure(self.api_key, self.model, "global")
        if failure is None:
            try:
                client = create_openai_client(self.api_key)
            except Exception as exc:
                failure = as_review_failure(exc, "global", "client")
        if failure is not None:
            failure.log(self.logger)
            self.review_control.stop_on(failure)
            result.failures.append(failure)
            coverage.skip_pending()
            result.coverage = coverage.summary()
            return result
        raw_findings: list[tuple[int, Any]] = []
        for index, part in enumerate(parts, start=1):
            if self.review_control.stopped_by is not None:
                coverage.skip_pending()
                break
            # Orkestreraren rapporterar redan starten; här bara delar.
            if len(parts) > 1:
                self._report(f"Granskar dokumentet som helhet (del {index} av {len(parts)})...")
            try:
                raw_text = self._call_model(client, part, index=index)
            except ReviewSkipped:
                coverage.mark(index, "skipped")
                continue
            except Exception as exc:
                failure = as_review_failure(exc, "global", "request", index)
                self.review_control.stop_on(failure)
                failure.log(self.logger)
                result.failures.append(failure)
                coverage.mark(index, "failed")
                continue
            try:
                items = self.parse_response(raw_text)
                raw_findings.extend((index, item) for item in items)
                coverage.mark(index, "completed")
            except Exception as exc:
                coverage.mark(index, "failed")
                failure = as_review_failure(exc, "global", "response", index)
                failure.log(self.logger)
                result.failures.append(failure)

        result.coverage = coverage.summary(self.review_control.attempts("global"))
        result.raw_count = len(raw_findings)
        self.validate(structure, raw_findings, result)
        self.logger.info(
            f"Global review: {len(result.findings)} findings accepted, "
            f"{len(result.rejected)} rejected, parts={result.parts}"
        )
        return result

    # ------------------------------------------------------------------
    # Modellanrop och tolkning
    # ------------------------------------------------------------------

    def _call_model(self, client, part: list[dict], *, index=None) -> str:
        lines = "\n".join(json.dumps(row, ensure_ascii=False) for row in part)
        messages = [
            {"role": "system", "content": self.policy},
            {"role": "user", "content": f"Här är dokumentet som ska granskas:\n{lines}"},
        ]
        try:
            response = self.review_control.call(
                lambda: client.chat.completions.create(
                    model=self.model, messages=messages, temperature=self.temperature,
                ), phase="global", logger=self.logger, part=index,
            )
        except ReviewSkipped:
            raise
        except Exception as exc:
            if self.usage_tracker is not None:
                self.usage_tracker.record_failure("global", self.model)
            raise ReviewFailed(as_review_failure(exc, "global", "request", index)) from None
        if self.usage_tracker is not None:
            rec = self.usage_tracker.record("global", self.model, getattr(response, "usage", None))
            self.logger.info(
                f"Token usage (global): prompt={rec.prompt_tokens}, completion={rec.completion_tokens}"
            )
        return response_text(response, "global")

    @staticmethod
    def parse_response(raw_text: str) -> list:
        text = (raw_text or "").strip()
        if text.startswith("```"):
            text = re.sub(r"^```(?:json)?", "", text).strip()
            text = re.sub(r"```$", "", text).strip()
        if not text:
            raise ValueError("Global review response was empty")
        try:
            parsed = json.loads(text)
        except json.JSONDecodeError:
            # Sista utväg: första JSON-objektet eller -listan i svaret
            match = re.search(r"(\{.*\}|\[.*\])", text, re.DOTALL)
            if not match:
                raise ValueError("Global review response was not JSON")
            parsed = json.loads(match.group(1))
        if isinstance(parsed, dict):
            parsed = parsed.get("findings")
        if not isinstance(parsed, list):
            raise ValueError("Global review response must contain a list of findings")
        return parsed

    # ------------------------------------------------------------------
    # Validering
    # ------------------------------------------------------------------

    def validate(self, structure: dict, raw_findings: list[tuple[int, Any]], result: GlobalReviewResult) -> None:
        texts = {
            e["element_id"]: e.get("text") or ""
            for e in structure.get("elements", [])
            if e.get("type") in OUTLINE_TYPES
        }
        elements = {e["element_id"]: e for e in structure.get("elements", [])}
        # Föreslagen ordning får bara innehålla avsnittsrubriker i brödtexten,
        # inte rubriker i faktarutor, tabeller eller textrutor.
        heading_ids = {
            self._normalize_heading(e.get("text") or ""): e["element_id"]
            for e in structure.get("elements", [])
            if is_section_heading(e)
        }
        seen: set[tuple[str, frozenset]] = set()
        per_category: dict[str, int] = {}
        cover_ids, chapter_of, top_level = self._document_regions(structure)

        for part, item in raw_findings:
            if not isinstance(item, dict):
                result.rejected.append(RejectedFinding("not_an_object", {"value": repr(item)}))
                continue

            category = str(item.get("category") or "").strip()
            if category not in GLOBAL_CATEGORIES:
                result.rejected.append(RejectedFinding("unsupported_category", item))
                continue

            description = str(item.get("description") or "").strip()
            if not description:
                result.rejected.append(RejectedFinding("missing_description", item))
                continue

            raw_ids = item.get("element_ids") or []
            if isinstance(raw_ids, str):
                raw_ids = [raw_ids]
            ids = []
            mentions_generated = False
            for element_id in raw_ids:
                element_id = str(element_id)
                if elements.get(element_id, {}).get("type") == GENERATED_TYPE:
                    mentions_generated = True   # platshållare kan aldrig ingå
                    continue
                if element_id in texts and element_id not in ids:
                    ids.append(element_id)
            if not ids:
                reason = "generated_content" if mentions_generated else "unknown_element_ids"
                result.rejected.append(RejectedFinding(reason, item))
                continue

            quote = " ".join(str(item.get("quote") or "").split())[:MAX_QUOTE_CHARS]
            anchor = next((i for i in ids if quote and self._contains(texts[i], quote)), None)
            if anchor is None:
                result.rejected.append(RejectedFinding("quote_not_found", item))
                continue
            # Elementet som innehåller citatet blir ankare (först i listan).
            ids.remove(anchor)
            ids.insert(0, anchor)

            # Omslaget (allt före den första avsnittsrubriken) kommenteras aldrig:
            # titel, omslagsrutor och kolofon följer ofta en mall.
            if anchor in cover_ids and not (category == "error" and PLACEHOLDER_RE.search(quote)):
                result.rejected.append(RejectedFinding("cover_material", item))
                continue
            ids = [ids[0]] + [i for i in ids[1:] if i not in cover_ids]

            if category in HEADING_ANCHOR_CATEGORIES and not self._is_heading(elements.get(anchor, {})):
                result.rejected.append(RejectedFinding("anchor_not_a_heading", item))
                continue
            # Disposition gäller avsnitt: ankaret måste vara en avsnittsrubrik i
            # brödtexten. Rubriker i faktarutor och tabeller (t.ex. en ruta på
            # omslagets insida som ingår i mallen) är inte avsnitt.
            if category == "disposition" and not is_section_heading(elements.get(anchor, {})):
                result.rejected.append(RejectedFinding("anchor_not_a_section_heading", item))
                continue
            # Kapitlens ordning på översta nivån följer ofta en konvention (genre,
            # organisation, mall). Disposition föreslås bara inom ett kapitel.
            if category == "disposition" and elements[anchor].get("heading_level") == top_level:
                result.rejected.append(RejectedFinding("top_level_order", item))
                continue

            if len(ids) < MIN_LOCATIONS.get(category, 2):
                result.rejected.append(RejectedFinding(f"{category}_needs_two_locations", item))
                continue

            # Rubriker som återkommer (t.ex. samma inledning i flera faktarutor)
            # är avsiktliga och räknas inte som upprepning; policyn säger detsamma.
            if category == "repetition" and all(self._is_heading(elements.get(i, {})) for i in ids):
                result.rejected.append(RejectedFinding("repetition_of_headings", item))
                continue

            related_quote = " ".join(str(item.get("related_quote") or "").split())[:MAX_QUOTE_CHARS]
            if category in CATEGORIES_REQUIRING_RELATED_QUOTE and not related_quote:
                result.rejected.append(RejectedFinding("missing_related_quote", item))
                continue
            if related_quote:
                related = next((i for i in ids[1:] if self._contains(texts[i], related_quote)), None)
                if related is None:
                    if category in CATEGORIES_REQUIRING_RELATED_QUOTE:
                        result.rejected.append(RejectedFinding("related_quote_not_found", item))
                        continue
                    related_quote = ""   # frivilligt citat som inte stämmer tas bort
                else:
                    # Elementet med det motstridiga citatet blir andra i listan.
                    ids.remove(related)
                    ids.insert(1, related)

            key = (category, frozenset(ids))
            if key in seen:
                result.rejected.append(RejectedFinding("duplicate", item))
                continue
            seen.add(key)

            if (
                len(result.findings) >= MAX_FINDINGS
                or per_category.get(category, 0) >= MAX_PER_CATEGORY.get(category, MAX_FINDINGS)
            ):
                result.rejected.append(RejectedFinding("over_limit", item))
                continue
            per_category[category] = per_category.get(category, 0) + 1

            # Föreslagen ordning godtas bara om alla rubriker finns i dokumentet;
            # annars tas den bort men iakttagelsen behålls.
            proposed_order: list[str] = []
            raw_order = item.get("proposed_order") if category == "disposition" else None
            if isinstance(raw_order, list) and raw_order:
                matched_ids = [heading_ids.get(self._normalize_heading(str(h))) for h in raw_order]
                # Bara underavsnitt i samma kapitel som ankaret.
                same_chapter = all(
                    i is not None
                    and elements[i].get("heading_level") != top_level
                    and chapter_of.get(i) == chapter_of.get(anchor)
                    for i in matched_ids
                )
                if same_chapter and len(matched_ids) >= 2:
                    proposed_order = [" ".join(elements[i]["text"].split()) for i in matched_ids]

            result.findings.append(GlobalFinding(
                category=category,
                element_ids=ids,
                quote=quote,
                description=description,
                proposal=str(item.get("proposal") or "").strip(),
                part=part,
                related_quote=related_quote,
                proposed_order=proposed_order,
            ))

    @staticmethod
    def _document_regions(structure: dict) -> tuple[set[str], dict[str, Optional[str]], Optional[int]]:
        """
        (omslagets element-id, {element-id: id för kapitlets rubrik}, översta
        rubriknivån). Omslaget är allt före den första avsnittsrubriken i
        läsordning; utan avsnittsrubriker finns inget omslag.
        """
        ordered = sorted(
            (e for e in structure.get("elements", []) if e.get("doc_order") is not None),
            key=lambda e: e["doc_order"],
        )
        section_headings = [e for e in ordered if is_section_heading(e)]
        if not section_headings:
            return set(), {}, None
        top_level = min(e["heading_level"] for e in section_headings)
        first_order = section_headings[0]["doc_order"]

        cover_ids = {e["element_id"] for e in ordered if e["doc_order"] < first_order}
        chapter_of: dict[str, Optional[str]] = {}
        chapter = None
        for element in ordered:
            if is_section_heading(element) and element["heading_level"] == top_level:
                chapter = element["element_id"]
            chapter_of[element["element_id"]] = chapter
        return cover_ids, chapter_of, top_level

    @staticmethod
    def _is_heading(element: dict) -> bool:
        return (
            (element.get("heading_level") or 0) >= 1
            and bool((element.get("text") or "").strip())
            and not is_caption(element)
        )

    @staticmethod
    def _normalize_heading(text: str) -> str:
        return " ".join(text.split()).strip(" .:").casefold()

    @staticmethod
    def _contains(text: str, quote: str) -> bool:
        """
        Citatet finns i texten (blanksteg normaliserade). Ett citat med
        utelämningstecken ("…" eller "...") godtas om alla delar finns i
        ordning och minst en del är tillräckligt lång för att inte vara slump.
        """
        normalized = " ".join(text.split())
        if quote in normalized:
            return True
        fragments = [f for f in _ELLIPSIS_RE.split(quote) if f.strip()]
        if len(fragments) < 2 and not _ELLIPSIS_RE.search(quote):
            return False
        if not fragments or max(len(f) for f in fragments) < MIN_QUOTE_FRAGMENT_CHARS:
            return False
        position = 0
        for fragment in fragments:
            index = normalized.find(fragment, position)
            if index < 0:
                return False
            position = index + len(fragment)
        return True

    def _report(self, message: str) -> None:
        self.logger.info(message)
        if self.progress_callback is not None:
            try:
                self.progress_callback(message)
            except Exception:
                self.logger.warning("Progress callback failed in global analyzer")
