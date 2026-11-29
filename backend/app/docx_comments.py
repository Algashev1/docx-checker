"""Attach checker findings to a copy of the .docx as native Word comments."""

import datetime
import re

import docx
from docx.enum.text import WD_COLOR_INDEX, WD_UNDERLINE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from .rule_engine import _resolve_run_font_name, _resolve_run_font_size


DEFAULT_AUTHOR = "Проверка оформления"
DEFAULT_INITIALS = "ПО"


def _comment_runs(paragraph):
    """Runs with visible text that can carry a comment range."""
    runs = [run for run in paragraph.runs if run.text and run.text.strip()]
    if not runs:
        return None
    return runs


def _issue_target_runs(paragraph, issue, document):
    """
    Pick the runs that actually carry the defect and the Word highlight colour
    to use for them. Falls back to the whole paragraph when the run cannot be
    identified from the issue message.
    """
    runs = _comment_runs(paragraph) or []
    if not runs:
        return [], None

    message = issue.message or ""

    if issue.rule_code == "font_size":
        match = re.search(r"обнаружено\s+([\d.,]+)\s+пт", message)
        if match:
            target = float(match.group(1).replace(",", "."))
            wrong = []
            for run in runs:
                size = _resolve_run_font_size(run, paragraph, document)
                if size is not None and abs(size.pt - target) < 0.15:
                    wrong.append(run)
            if wrong:
                return wrong, WD_COLOR_INDEX.YELLOW

    if issue.rule_code == "font_name":
        match = re.search(r"обнаружено\s+«([^»]+)»", message)
        if match:
            target = match.group(1).strip().lower()
            wrong = [
                run for run in runs
                if (_resolve_run_font_name(run, paragraph, document) or "").strip().lower() == target
            ]
            if wrong:
                return wrong, WD_COLOR_INDEX.RED

    if issue.rule_code == "text_color":
        colors = {value.upper() for value in re.findall(r"#([0-9A-Fa-f]{6})", message)}
        if colors:
            wrong = []
            for run in runs:
                try:
                    rgb = str(run.font.color.rgb).upper()
                except Exception:
                    continue
                if rgb in colors:
                    wrong.append(run)
            if wrong:
                return wrong, WD_COLOR_INDEX.YELLOW

    return runs, None


def _mark_run(run, highlight):
    """Yellow/red highlight plus a red wavy underline for the offending text."""
    run.font.highlight_color = highlight
    run.font.underline = WD_UNDERLINE.WAVY
    rpr = run._r.get_or_add_rPr()
    underline = rpr.find(qn("w:u"))
    if underline is not None:
        underline.set(qn("w:color"), "C00000")


def _remove_existing_comments(document):
    """Drop comments from a previously generated report before re-commenting."""
    try:
        for rel in list(document.part.rels.values()):
            if rel.reltype.endswith("/comments"):
                document.part.drop_rel(rel.rId)
    except Exception:
        pass
    body = document.element.body
    for element in list(body.iter()):
        if element.tag in (
            qn("w:commentRangeStart"),
            qn("w:commentRangeEnd"),
            qn("w:commentReference"),
        ):
            parent = element.getparent()
            if parent is not None:
                parent.remove(element)


def _clear_annotation_formatting(document):
    """Remove red highlight / wavy underline left by an older review."""
    body = document.element.body
    for run in list(body.iter(qn("w:r"))):
        rpr = run.find(qn("w:rPr"))
        if rpr is None:
            continue
        for tag in ("w:highlight",):
            for element in list(rpr.findall(qn(tag))):
                rpr.remove(element)
        for underline in list(rpr.findall(qn("w:u"))):
            value = underline.get(qn("w:val"))
            color = underline.get(qn("w:color"))
            if value in {"wave", "dotted", "dash", "single"} or color:
                rpr.remove(underline)


def build_commented_docx(
    source_path,
    issues,
    output_path,
    *,
    rule_names=None,
    author=DEFAULT_AUTHOR,
    initials=DEFAULT_INITIALS,
):
    """
    Save a copy of `source_path` with one Word comment per commented paragraph.

    `issues` is an iterable of objects with `paragraph_index`, `message`,
    `rule_code` and `severity` (the ORM Issue rows or rule-engine Issue
    objects both work). Document-level issues (paragraph_index < 0) and
    paragraphs without text runs are skipped.

    For font size / font name / colour issues the comment is anchored to the
    offending runs and those runs are highlighted (yellow, or red for a wrong
    font) so the student sees the exact fragment, not the whole paragraph.

    Returns {"comments": int, "skipped": int}.
    """
    document = docx.Document(source_path)
    _remove_existing_comments(document)
    _clear_annotation_formatting(document)
    rule_names = rule_names or {}

    by_paragraph = {}
    skipped = 0
    unattached = []
    for issue in issues:
        index = getattr(issue, "paragraph_index", -1)
        if index is None or index < 0:
            skipped += 1
            unattached.append(issue)
            continue
        by_paragraph.setdefault(index, []).append(issue)

    comments_added = 0
    for index in sorted(by_paragraph):
        if index >= len(document.paragraphs):
            skipped += len(by_paragraph[index])
            unattached.extend(by_paragraph[index])
            continue
        paragraph = document.paragraphs[index]
        runs = _comment_runs(paragraph)
        if runs is None:
            skipped += len(by_paragraph[index])
            unattached.extend(by_paragraph[index])
            continue

        group = by_paragraph[index]
        targets = []
        highlight = None
        for issue in group:
            issue_runs, issue_highlight = _issue_target_runs(paragraph, issue, document)
            targets.extend(issue_runs)
            if issue_highlight is not None:
                highlight = issue_highlight

        # Preserve document order and drop duplicates while keeping the
        # original Run objects (they are what add_comment needs). Compare the
        # underlying XML elements: python-docx creates a fresh Run wrapper on
        # every paragraph.runs access, so object identity of the wrappers is
        # not stable.
        target_elements = {id(run._r) for run in targets}
        seen = set()
        ordered_targets = []
        for run in paragraph.runs:
            element_id = id(run._r)
            if element_id in target_elements and element_id not in seen:
                seen.add(element_id)
                ordered_targets.append(run)
        targets = ordered_targets or runs

        if highlight is not None:
            for run in targets:
                _mark_run(run, highlight)

        comment = document.add_comment(
            targets,
            text="",
            author=author,
            initials=initials,
        )
        first = True
        for issue in group:
            target = comment.paragraphs[0] if first else comment.add_paragraph()
            first = False
            label = rule_names.get(issue.rule_code, issue.rule_code)
            prefix = target.add_run(f"{label} ({issue.rule_code}): ")
            prefix.bold = True
            prefix.font.size = Pt(9)
            body = target.add_run(issue.message)
            body.font.size = Pt(9)
        comments_added += 1

    if unattached:
        # Document-level findings (margins, blank paragraphs, whole-table
        # issues) have no text run to anchor to. Attach each one to the nearest
        # non-empty paragraph so a blank line is not reported on the title page.
        def nearest_target(index):
            if index is not None and index >= 0:
                for candidate in range(index, len(document.paragraphs)):
                    if _comment_runs(document.paragraphs[candidate]) is not None:
                        return candidate
                for candidate in range(index - 1, -1, -1):
                    if _comment_runs(document.paragraphs[candidate]) is not None:
                        return candidate
            return next(
                (i for i, p in enumerate(document.paragraphs) if _comment_runs(p) is not None),
                None,
            )

        pending = {}
        for issue in unattached:
            anchor = nearest_target(getattr(issue, "paragraph_index", -1))
            if anchor is not None:
                pending.setdefault(anchor, []).append(issue)

        for anchor, group in sorted(pending.items()):
            targets = _comment_runs(document.paragraphs[anchor])
            comment = document.add_comment(
                targets,
                text="",
                author=author,
                initials=initials,
            )
            first = True
            for issue in group:
                target = comment.paragraphs[0] if first else comment.add_paragraph()
                first = False
                label = rule_names.get(issue.rule_code, issue.rule_code)
                prefix = target.add_run(f"{label} ({issue.rule_code}): ")
                prefix.bold = True
                prefix.font.size = Pt(9)
                body = target.add_run(issue.message)
                body.font.size = Pt(9)
            comments_added += 1
        skipped = 0

    document.core_properties.comments = (
        f"Автоматическая проверка оформления от {datetime.date.today():%d.%m.%Y}; "
        f"комментариев: {comments_added}."
    )
    document.save(output_path)
    return {"comments": comments_added, "skipped": skipped}

