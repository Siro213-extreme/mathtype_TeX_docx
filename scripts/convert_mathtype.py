"""Convert explicitly listed TeX spans to embedded MathType equations in Word."""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path

from verify_mathtype import MAIN, PROG_ID, inventory, verify_preservation


MACRO = "MTCommand_TeXToggle"
OBJECT_MARK = "\x01"
ID = re.compile(r"[a-zA-Z0-9][a-zA-Z0-9_.-]{0,63}")
NUMBER = re.compile(r"\([0-9]+(?:[.-][0-9]+)*\)")


@dataclass(frozen=True)
class Target:
    id: str
    paragraph: int
    kind: str
    tex: str
    number: str | None = None


def utf16_len(text):
    return len(text.encode("utf-16-le")) // 2


def load_targets(path):
    payload = json.loads(path.read_text(encoding="utf-8-sig"))
    if (not isinstance(payload, dict) or set(payload) != {"version", "targets"}
            or type(payload["version"]) is not int or payload["version"] != 1):
        raise ValueError("Use a version 1 manifest with 'version' and 'targets'")
    raw = payload["targets"]
    if not isinstance(raw, list) or not raw:
        raise ValueError("The manifest must contain at least one target")
    result, identifiers = [], set()
    for index, row in enumerate(raw, 1):
        if not isinstance(row, dict):
            raise ValueError(f"Target {index}: expected a JSON object")
        try:
            t = Target(**row)
        except TypeError as exc:
            raise ValueError(f"Target {index}: {exc}") from exc
        if not isinstance(t.id, str) or not ID.fullmatch(t.id) or t.id in identifiers:
            raise ValueError(f"Target {index}: invalid or repeated id")
        if type(t.paragraph) is not int or t.paragraph < 1:
            raise ValueError(f"{t.id}: paragraph must be a positive 1-based integer")
        if t.kind not in ("inline", "display") or not isinstance(t.tex, str):
            raise ValueError(f"{t.id}: expected a TeX string and kind 'inline' or 'display'")
        opening, closing = ("$", "$") if t.kind == "inline" else (r"\[", r"\]")
        if (not t.tex.startswith(opening) or not t.tex.endswith(closing)
                or not t.tex[len(opening):-len(closing)].strip()
                or any(ord(c) < 32 for c in t.tex) or utf16_len(t.tex) > 255):
            raise ValueError(f"{t.id}: expected one delimited TeX span, up to 255 UTF-16 units, with no line breaks")
        if t.number is not None and (t.kind != "display" or not isinstance(t.number, str) or not NUMBER.fullmatch(t.number)):
            raise ValueError(f"{t.id}: number is allowed only on a display target; use e.g. '(1)' or '(2.3)'")
        identifiers.add(t.id)
        result.append(t)
    return result


@contextmanager
def word_session():
    import pythoncom
    import win32process
    from win32com.client import DispatchEx

    pythoncom.CoInitialize()
    app, own = None, False
    try:
        existing = set(win32process.EnumProcesses())
        app = DispatchEx("Word.Application")
        if app.Documents.Count:
            raise RuntimeError("Word returned a session that already has documents; close Word and retry")
        with temporary_doc(app) as blank:
            _, pid = win32process.GetWindowThreadProcessId(blank.ActiveWindow.Hwnd)
        if pid in existing:
            raise RuntimeError("Word did not create an independent process; close Word and retry")
        own = True
        app.Visible = False
        app.DisplayAlerts = 0
        yield app
    finally:
        try:
            if own:
                app.Quit(SaveChanges=0)
        finally:
            pythoncom.CoUninitialize()


@contextmanager
def temporary_doc(app, path=None):
    if path is None:
        doc = app.Documents.Add(Visible=True)
    else:
        doc = app.Documents.Open(FileName=str(path), ReadOnly=True, ConfirmConversions=False,
                                 AddToRecentFiles=False, Visible=True, OpenAndRepair=False)
    try:
        yield doc
    finally:
        doc.Close(SaveChanges=0)


def shapes(doc):
    return sorted((s for s in doc.InlineShapes if s.Type == 1 and
                   s.OLEFormat.ClassType.casefold() == PROG_ID.casefold()), key=lambda s: s.Range.Start)


def probe(app):
    # Include surrounding prose to avoid the plug-in's inline/display prompt.
    with temporary_doc(app) as doc:
        doc.Content.Text = "Probe $x+1$ stays inline."
        doc.Range(6, 11).Select()
        try:
            app.Run(MACRO)
        except Exception as exc:
            raise RuntimeError(f"MathType probe could not run {MACRO}; check the desktop Word add-in: {exc}") from exc
        if len(shapes(doc)) != 1 or "$x+1$" in doc.Content.Text:
            raise RuntimeError("MathType probe did not create an embedded object; check the Word add-in")
    return {"word_version": str(app.Version), "word_build": str(app.Build), "macro": MACRO}


def locate(doc, target):
    if target.paragraph > doc.Paragraphs.Count:
        raise ValueError(f"{target.id}: missing paragraph {target.paragraph}")
    paragraph = doc.Paragraphs(target.paragraph).Range
    if paragraph.StoryType != 1 or paragraph.Information(12):  # main story; wdWithInTable
        raise ValueError(f"{target.id}: only ordinary body paragraphs are supported")
    text = paragraph.Text
    if text.count(target.tex) != 1:
        raise ValueError(f"{target.id}: expected exactly one literal match in paragraph {target.paragraph}")
    if target.kind == "display" and text.strip("\r \t") != target.tex:
        raise ValueError(f"{target.id}: display TeX must be on its own paragraph without existing numbering or fields")
    if target.kind == "inline" and text.strip("\r \t") == target.tex:
        raise ValueError(f"{target.id}: use surrounding prose for inline TeX, or declare a display target")

    match = paragraph.Duplicate
    finder = match.Find
    finder.ClearFormatting()
    finder.IgnoreSpace = False
    finder.IgnorePunct = False
    needle = target.tex.replace("^", "^^")
    found = len(needle) <= 255 and finder.Execute(
        FindText=needle, MatchCase=True, MatchWholeWord=False, MatchWildcards=False,
        MatchSoundsLike=False, MatchAllWordForms=False, Forward=True, Wrap=0, Format=False)
    if not found or match.Text != target.tex:
        if paragraph.Fields.Count or paragraph.InlineShapes.Count:
            raise ValueError(f"{target.id}: Word could not map the exact span in a paragraph containing objects or fields")
        start = paragraph.Start + utf16_len(text[:text.index(target.tex)])
        match = doc.Range(start, start + utf16_len(target.tex))
    if match.Text != target.tex or match.Fields.Count or match.InlineShapes.Count:
        raise ValueError(f"{target.id}: did not obtain an exact TeX-only Word selection")
    return match, paragraph


def paragraphs(doc):
    return [p.Range.Text for p in doc.Paragraphs]


def fields(doc):
    return [(f.Type, f.Code.Text) for f in doc.Fields
            if not f.Code.Text.strip().casefold().startswith("embed " + PROG_ID.casefold())]


def display_layout(doc, shape, target, count):
    p = shape.Range.Paragraphs(1).Range
    if p.Text.strip("\r\t " + OBJECT_MARK):
        raise ValueError(f"{target.id}: display paragraph contains unexpected text")
    doc.Range(p.Start, shape.Range.Start).Text = "\t" if target.number else ""
    p = shape.Range.Paragraphs(1).Range
    doc.Range(shape.Range.End, p.End - 1).Text = "\t" + target.number if target.number else ""
    p = shape.Range.Paragraphs(1).Range
    if target.number:
        fmt = p.ParagraphFormat
        fmt.Alignment, fmt.LeftIndent, fmt.RightIndent, fmt.FirstLineIndent = 0, 0, 0, 0
        page = p.Sections(1).PageSetup
        width = page.PageWidth - page.LeftMargin - page.RightMargin
        fmt.TabStops.ClearAll()
        fmt.TabStops.Add(Position=width / 2, Alignment=1)
        fmt.TabStops.Add(Position=width, Alignment=2)
    if doc.Paragraphs.Count == count + 1 and p.End < doc.Content.End:
        extra = doc.Range(p.End, p.End + 1)
        if extra.Text == "\r":  # the add-in can insert a blank after a display formula
            extra.Delete()


def convert_one(app, doc, target):
    match, paragraph = locate(doc, target)
    p_start, count = paragraph.Start, doc.Paragraphs.Count
    before = shapes(doc)
    rank = sum(s.Range.Start < match.Start for s in before)
    match.Select()
    app.Run(MACRO)
    updated = shapes(doc)
    if len(updated) != len(before) + 1 or updated[rank].Range.Paragraphs(1).Range.Start != p_start:
        raise ValueError(f"{target.id}: the expected new MathType object was not inserted in the target paragraph")
    if target.kind == "display":
        display_layout(doc, updated[rank], target, count)


def progress(stage, phase):
    (stage / "phase.txt").write_text(phase, encoding="utf-8")


def verify_reopened(app, output, planned, targets, expected_text, expected_fields):
    with temporary_doc(app, output) as doc:
        if paragraphs(doc) != expected_text or fields(doc) != expected_fields:
            raise ValueError("Reopening changed the expected paragraph text or existing field codes")
        lookup = {t.id: t for t in targets}
        actual = shapes(doc)
        if len(actual) != len(planned):
            raise ValueError("Word did not reopen all expected MathType objects")
        for index in reversed(range(len(planned))):
            if not isinstance(planned[index], str):
                continue
            t = lookup[planned[index]]
            progress(output.parent, f"reading saved target {t.id}")
            actual = shapes(doc)
            s = actual[index]
            if s.Width <= 0 or s.Height <= 0:
                raise ValueError(f"{t.id}: Word reported an empty formula preview")
            start = s.Range.Start
            s.Range.Select()
            app.Run(MACRO)
            length = utf16_len(t.tex)
            end = min(doc.Content.End, start + length + 2)
            span = doc.Range(max(0, start - 2), end).Text
            if t.tex not in span or len(shapes(doc)) != len(actual) - 1:
                raise ValueError(f"{t.id}: MathType did not read the expected TeX back from the saved object")


def convert(app, source, targets, output):
    progress(output.parent, "locating targets in the input document")
    initial = inventory(source)
    with temporary_doc(app, source) as doc:
        if doc.ProtectionType != -1 or doc.TrackRevisions or doc.Revisions.Count:
            raise ValueError("Protected documents and documents with tracked changes are outside this conversion scope")
        baseline = shapes(doc)
        if len(baseline) != len(initial[MAIN]):
            raise ValueError("The body contains nested or non-inline MathType objects that cannot be mapped safely")
        expected = paragraphs(doc)
        expected_fields = fields(doc)
        ordered = []
        for t in targets:
            r, _ = locate(doc, t)
            ordered.append((r.Start, r.End, t))
            repl = f"\t{OBJECT_MARK}\t{t.number}" if t.number else OBJECT_MARK
            if t.kind == "display":
                expected[t.paragraph - 1] = repl + "\r"
            else:
                expected[t.paragraph - 1] = expected[t.paragraph - 1].replace(t.tex, repl, 1)
        ordered.sort(key=lambda row: row[0])
        for left, right in zip(ordered, ordered[1:]):
            if left[1] > right[0]:
                raise ValueError(f"Targets {left[2].id} and {right[2].id} overlap")

        # Interleave existing object hashes and target IDs in document order.
        all_positions = [(s.Range.Start, eq) for s, eq in zip(baseline, initial[MAIN])]
        all_positions.extend((start, t.id) for start, _, t in ordered)
        planned = [item for _, item in sorted(all_positions, key=lambda pair: pair[0])]
        for _, _, t in reversed(ordered):
            progress(output.parent, f"converting target {t.id}")
            try:
                convert_one(app, doc, t)
            except Exception as exc:
                raise RuntimeError(f"Target {t.id} (paragraph {t.paragraph}): {exc}") from exc
        if paragraphs(doc) != expected or fields(doc) != expected_fields:
            raise ValueError("Unplanned change to the paragraph text or existing fields; no output was published")
        progress(output.parent, "saving and reopening the Word document")
        doc.Range(0, 0).Select()
        doc.SaveAs2(FileName=str(output), FileFormat=12, AddToRecentFiles=False)

    report = verify_preservation(initial, inventory(output), planned)
    verify_reopened(app, output, planned, targets, expected, expected_fields)
    return {"converted": report, "read_back": sorted(report),
            "preserved_body_objects": len(initial[MAIN])}


def worker(stage):
    with word_session() as app:
        info = probe(app)
        if stage is not None:
            info.update(convert(app, stage / "input.docx", load_targets(stage / "manifest.json"), stage / "candidate.docx"))
    return info


def run_worker(stage, timeout):
    args = [sys.executable, "-B", str(Path(__file__).resolve()), "_worker"]
    if stage is not None:
        args.append(str(stage))
    try:
        result = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace",
                                timeout=timeout, stdin=subprocess.DEVNULL, creationflags=subprocess.CREATE_NO_WINDOW)
    except subprocess.TimeoutExpired as exc:
        phase = "checking Word and the MathType add-in"
        if stage is not None:
            try:
                phase = (stage / "phase.txt").read_text(encoding="utf-8") or phase
            except OSError:
                pass
        raise RuntimeError(f"Word/MathType timed out while {phase}; check for a Word dialog. No output was published.") from exc
    if result.returncode:
        raise RuntimeError(result.stderr.strip() or "Word/MathType worker failed; no output was published")
    return json.loads(result.stdout)


def reject_internet_mark(path):
    # A staging copy would not retain the NTFS alternate zone stream.
    try:
        with open(str(path) + ":Zone.Identifier", "rb"):
            pass
    except FileNotFoundError:
        return
    raise ValueError("Input has a Windows download marker; this converter requires a trusted local DOCX")


def publish(args):
    source = args.input.resolve(strict=True)
    output = args.output.absolute()
    if source.suffix.lower() != ".docx" or output.suffix.lower() != ".docx" or not source.is_file():
        raise ValueError("Input and new output must be .docx files")
    if not output.parent.is_dir() or os.path.lexists(output):
        raise ValueError("Output must be a new file in an existing directory")
    reject_internet_mark(source)
    load_targets(args.manifest)
    with tempfile.TemporaryDirectory(prefix="mathtype-stage-", dir=output.parent, ignore_cleanup_errors=True) as directory:
        stage = Path(directory)
        shutil.copyfile(source, stage / "input.docx")
        shutil.copyfile(args.manifest, stage / "manifest.json")
        report = run_worker(stage, args.timeout)
        (stage / "candidate.docx").rename(output)  # no replacement of existing output on Windows
    return {"output": str(output), **report}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    for name in ("preflight", "convert"):
        command = sub.add_parser(name)
        command.add_argument("--timeout", type=int, default=120, help="maximum worker seconds (default: 120)")
        if name == "convert":
            for option in ("input", "manifest", "output"):
                command.add_argument(f"--{option}", type=Path, required=True)
    sub.add_parser("_worker", help=argparse.SUPPRESS).add_argument("stage", nargs="?", type=Path)
    args = parser.parse_args(argv)
    try:
        if sys.platform != "win32":
            raise RuntimeError("OLE conversion requires Windows desktop Word and the MathType desktop Word add-in")
        if args.command == "_worker":
            info = worker(args.stage)
        elif args.timeout < 1:
            raise ValueError("Timeout must be positive")
        elif args.command == "preflight":
            info = run_worker(None, args.timeout)
        else:
            info = publish(args)
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        prefix = "" if args.command == "_worker" else "MathType OLE: "
        print(f"{prefix}{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
