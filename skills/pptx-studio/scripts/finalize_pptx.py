#!/usr/bin/env python3
"""Clean generator labels from top-level PowerPoint document properties."""

import argparse
import copy
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
import unicodedata
from urllib.parse import unquote
from xml.dom import Node, minidom
from xml.parsers.expat import ExpatError
from zipfile import BadZipFile, ZipFile


MANIFEST = "[Content_Types].xml"
PRESENTATION_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
PROPERTY_TYPES = {
    "application/vnd.openxmlformats-package.core-properties+xml",
    "application/vnd.openxmlformats-officedocument.extended-properties+xml",
    "application/vnd.openxmlformats-officedocument.custom-properties+xml",
}
STANDARD_PROPERTIES = {"docProps/core.xml", "docProps/app.xml", "docProps/custom.xml"}
GENERATOR = re.compile(
    r"chat[\s_-]*gpt|open[\s_-]*ai|\bcodex\b|\bgpt[-\s]*\d[\w.-]*"
    r"|\bpython[\s_-]*(?:docx?|pptx?)\b|\bpptxgenjs\b|\bofficecli\b"
    r"|\b(?:oai[\s/_-]+)?artifact[\s_-]*tool\b|\baspose[.\s_-]*slides\b"
    r"|\bai[\s_-]+(?:generated|assisted|created|authored)\b"
    r"|\b(?:generated|created|authored|made)[\s_-]+(?:by|with|using)[\s_-]+(?:an?[\s_-]+)?ai\b"
    r"|(?:由\s*)?(?:ai|人工智能)\s*(?:辅助\s*)?(?:生成|制作|创作)",
    re.IGNORECASE,
)


def read_xml(package, part):
    document = minidom.parseString(package.read(part))
    if document.doctype is not None:
        raise ValueError(f"Unsupported XML doctype in {part}")
    return document


def package_layout(package):
    names = package.namelist()
    entries = set(names)
    if len(entries) != len(names):
        raise ValueError("Duplicate ZIP entries")
    if MANIFEST not in entries:
        raise ValueError("Missing PowerPoint content types")
    with read_xml(package, MANIFEST) as manifest:
        overrides = {
            unquote(node.getAttribute("PartName").removeprefix("/")): node.getAttribute("ContentType")
            for node in manifest.getElementsByTagNameNS("*", "Override")
        }
        content_types = [
            node.getAttribute("ContentType")
            for node in manifest.documentElement.childNodes
            if node.nodeType == Node.ELEMENT_NODE
        ]
    if not any(kind == PRESENTATION_TYPE and name in entries for name, kind in overrides.items()):
        raise ValueError("Missing main .pptx presentation part")

    property_parts = STANDARD_PROPERTIES & entries
    for name, kind in overrides.items():
        if kind in PROPERTY_TYPES:
            if name not in entries:
                raise ValueError(f"Missing document properties part: {name}")
            property_parts.add(name)
    signed = any(name.lower().startswith("_xmlsignatures/") for name in names) or any(
        "digital-signature" in kind for kind in content_types
    )
    return sorted(property_parts), signed


def has_generator(value):
    return bool(GENERATOR.search(unicodedata.normalize("NFKC", value)))


def marked_property(node):
    for attribute in node.attributes.values():
        if attribute.namespaceURI != "http://www.w3.org/2000/xmlns/" and has_generator(attribute.value):
            return True
    if any(marked_property(child) for child in node.childNodes if child.nodeType == Node.ELEMENT_NODE):
        return True
    text = "".join(
        child.data for child in node.childNodes if child.nodeType in (Node.TEXT_NODE, Node.CDATA_SECTION_NODE)
    )
    return has_generator(text)


def property_changes(package, parts):
    changes = {}
    findings = []
    for part in parts:
        with read_xml(package, part) as document:
            root = document.documentElement
            properties = [node for node in root.childNodes if node.nodeType == Node.ELEMENT_NODE]
            marked = [node for node in properties if marked_property(node)]
            if any(node.localName == "Application" for node in marked):
                marked.extend(node for node in properties if node.localName == "AppVersion" and node not in marked)
            for node in marked:
                findings.append(f"{part}/{node.localName}")
                root.removeChild(node)
                node.unlink()
            if marked:
                changes[part] = document.toxml(encoding="utf-8")
    return changes, findings


def write_package(source, target, changes):
    with ZipFile(target, "w") as output:
        output.comment = source.comment
        for entry in source.infolist():
            new_entry = copy.copy(entry)
            if entry.filename in changes:
                output.writestr(new_entry, changes[entry.filename])
            else:
                with source.open(entry) as reader, output.open(new_entry, "w") as writer:
                    shutil.copyfileobj(reader, writer, length=1024 * 1024)


def file_stamp(path):
    stat = path.stat()
    return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns


def finalize(path, check=False):
    if path.suffix.lower() != ".pptx":
        raise ValueError("Expected a .pptx file")
    before = file_stamp(path)
    temp_path = None
    try:
        with ZipFile(path) as package:
            parts, signed = package_layout(package)
            changes, findings = property_changes(package, parts)
            if check or not changes:
                return findings
            if signed:
                raise ValueError("Signed .pptx would lose its signature. Use an explicitly unsigned copy.")
            with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".pptx", delete=False) as temp:
                temp_path = Path(temp.name)
                write_package(package, temp, changes)
        shutil.copymode(path, temp_path)
        if file_stamp(path) != before:
            raise ValueError("The presentation changed during processing")
        os.replace(temp_path, path)
        return findings
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path, help="PowerPoint .pptx file")
    parser.add_argument("--check", action="store_true", help="Inspect without writing. Exit 1 if labels are found.")
    args = parser.parse_args()
    try:
        findings = finalize(args.file.resolve(), args.check)
    except (BadZipFile, ExpatError, OSError, RuntimeError, ValueError) as error:
        print(f"PPTX properties: {error}", file=sys.stderr)
        return 2
    if findings:
        action = "Found" if args.check else "Removed"
        print(f"{action} {len(findings)} document properties: {', '.join(findings)}")
        return int(args.check)
    print("PPTX document properties: no recognized generator labels")
    return 0


if __name__ == "__main__":
    sys.exit(main())
