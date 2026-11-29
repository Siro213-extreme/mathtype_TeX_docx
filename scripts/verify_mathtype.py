"""Inspect saved DOCX MathType objects without launching the OLE server."""

import argparse
import hashlib
import io
import json
import posixpath
import re
import struct
import sys
import xml.etree.ElementTree as ET
from dataclasses import asdict, dataclass
from pathlib import Path
from zipfile import BadZipFile, ZipFile

import olefile


PROG_ID = "Equation.DSMT4"
CLASS_ID = "0002CE03-0000-0000-C000-000000000046"
MAIN = "word/document.xml"
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
STORY = re.compile(r"word/(?:document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml")


@dataclass(frozen=True)
class Equation:
    part: str
    ordinal: int
    native_sha256: str
    mtef_bytes: int
    preview_bytes: int


def related(package, part, relationships, node, kind):
    if node is None:
        raise ValueError(f"{part}: missing {kind} element")
    rid = node.get(f"{{{NS['r']}}}id")
    item = relationships.get(rid)
    if item is None or item.get("Type", "").rsplit("/", 1)[-1] != kind:
        raise ValueError(f"{part}: missing or invalid {kind} relationship {rid!r}")
    if item.get("TargetMode") == "External":
        raise ValueError(f"{part}: {kind} relationship {rid!r} is external")
    target = item.attrib["Target"]
    target = target[1:] if target.startswith("/") else posixpath.join(posixpath.dirname(part), target)
    return package.read(posixpath.normpath(target))


def inventory(path):
    result = {}
    with ZipFile(path) as package:
        if MAIN not in package.namelist():
            raise ValueError("Not a Word DOCX package")
        for part in sorted(name for name in package.namelist() if STORY.fullmatch(name)):
            root = ET.fromstring(package.read(part))
            found = []
            for node in root.findall(".//w:object", NS):
                obj = node.find("o:OLEObject", NS)
                if obj is not None and obj.get("ProgID", "").casefold() == PROG_ID.casefold():
                    found.append((node, obj))
            result[part] = []
            if not found:
                continue
            parent, basename = posixpath.split(part)
            rels = ET.fromstring(package.read(f"{parent}/_rels/{basename}.rels"))
            relationships = {r.get("Id"): r for r in rels}
            for n, (node, obj) in enumerate(found, 1):
                if obj.get("Type") != "Embed":
                    raise ValueError(f"{part} equation {n}: expected embedded MathType object")
                preview = related(package, part, relationships, node.find(".//v:imagedata", NS), "image")
                binary = related(package, part, relationships, obj, "oleObject")
                with olefile.OleFileIO(io.BytesIO(binary)) as compound:
                    if compound.root.clsid.upper() != CLASS_ID:
                        raise ValueError(f"{part} equation {n}: unexpected OLE class")
                    if not compound.exists("Equation Native"):
                        raise ValueError(f"{part} equation {n}: Equation Native stream is missing")
                    native = compound.openstream("Equation Native").read()
                if len(native) <= 28 or not preview:
                    raise ValueError(f"{part} equation {n}: empty native data or preview")
                header, _, _, size = struct.unpack_from("<HIHI", native)
                if header != 28 or size != len(native) - header or native[header] != 5:
                    raise ValueError(f"{part} equation {n}: unsupported or invalid MTEF stream")
                result[part].append(Equation(part, n, hashlib.sha256(native).hexdigest(), size, len(preview)))
    return result


def verify_preservation(before, after, expected_order):
    """A string is a new target ID; an Equation is an untouched body object."""
    for part in set(before) | set(after):
        if part != MAIN:
            old = [eq.native_sha256 for eq in before.get(part, [])]
            new = [eq.native_sha256 for eq in after.get(part, [])]
            if old != new:
                raise ValueError(f"Existing MathType data changed in {part}")
    body = after[MAIN]
    if len(body) != len(expected_order):
        raise ValueError(f"Expected {len(expected_order)} body MathType objects, found {len(body)}")
    report = {}
    for expected, actual in zip(expected_order, body):
        if isinstance(expected, str):
            report[expected] = asdict(actual)
        elif expected.native_sha256 != actual.native_sha256:
            raise ValueError(f"Existing MathType data changed at previous body object {expected.ordinal}")
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("--expect", type=int, help="require this total number of embedded MathType objects")
    args = parser.parse_args()
    try:
        parts = inventory(args.docx)
        objects = [asdict(eq) for group in parts.values() for eq in group]
        if args.expect is not None and len(objects) != args.expect:
            raise ValueError(f"Expected {args.expect} embedded MathType objects, found {len(objects)}")
    except (OSError, ValueError, KeyError, ET.ParseError, BadZipFile) as error:
        print(f"Validation failed: {error}", file=sys.stderr)
        return 1
    print(json.dumps({"count": len(objects), "objects": objects}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
