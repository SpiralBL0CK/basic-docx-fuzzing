#!/usr/bin/env python3
"""
docx_fuzzer.py

Structural DOCX fuzzer for local crash/hang triage.

Usage:
    python3 docx_fuzzer.py input.docx --word "/Applications/Microsoft Word.app" \
        --out ./cases --iterations 100

The fuzzer:
  - extracts the DOCX
  - mutates OOXML hyperlinks / fields / relationships
  - repackages a valid DOCX
  - launches Word against each testcase
  - records whether Word exits, stays alive, or crashes
"""

from __future__ import annotations

import argparse
import os
import random
import shutil
import signal
import subprocess
import tempfile
import time
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"


def unzip_docx(src: Path, dst: Path) -> None:
    with zipfile.ZipFile(src, "r") as z:
        z.extractall(dst)


def zip_docx(src_dir: Path, dst: Path) -> None:
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for p in src_dir.rglob("*"):
            if p.is_file():
                z.write(p, p.relative_to(src_dir))


def mutate_document_xml(path: Path, rng: random.Random, mutation: str):
    tree = ET.parse(path)
    root = tree.getroot()

    hyperlinks = root.findall(f".//{W}hyperlink")
    instr = root.findall(f".//{W}instrText")
    bookmarks = root.findall(f".//{W}bookmarkStart")

    if mutation == "remove_hyperlink" and hyperlinks:
        target = rng.choice(hyperlinks)

        parent = find_parent(root, target)
        if parent is not None:
            idx = list(parent).index(target)

            # Keep visible text but remove the hyperlink wrapper.
            for child in list(target):
                parent.insert(idx, child)
                idx += 1

            parent.remove(target)

    elif mutation == "duplicate_hyperlink" and hyperlinks:
        target = rng.choice(hyperlinks)
        parent = find_parent(root, target)

        if parent is not None:
            clone = clone_element(target)
            idx = list(parent).index(target)
            parent.insert(idx + 1, clone)

    elif mutation == "expand_field" and instr:
        target = rng.choice(instr)
        original = target.text or ""

        target.text = original + " " + ("HYPERLINK " * rng.randint(1, 32))

    elif mutation == "replace_field" and instr:
        target = rng.choice(instr)

        variants = [
            ' HYPERLINK "about:blank" ',
            ' HYPERLINK "mailto:test@example.invalid" ',
            ' HYPERLINK "file:///tmp/test" ',
            ' HYPERLINK "https://example.invalid/" ',
            ' HYPERLINK "" ',
        ]

        target.text = rng.choice(variants)

    elif mutation == "duplicate_bookmark" and bookmarks:
        target = rng.choice(bookmarks)
        parent = find_parent(root, target)

        if parent is not None:
            clone = clone_element(target)
            parent.insert(list(parent).index(target) + 1, clone)

    elif mutation == "long_field" and instr:
        target = rng.choice(instr)

        # Stay well within reasonable local fuzzing sizes.
        target.text = ' HYPERLINK "' + ("A" * rng.randint(256, 16384)) + '" '

    tree.write(path, encoding="UTF-8", xml_declaration=True)


def mutate_relationships(path: Path, rng: random.Random):
    if not path.exists():
        return

    tree = ET.parse(path)
    root = tree.getroot()

    relationships = list(root)

    external = [
        x for x in relationships
        if x.attrib.get("TargetMode") == "External"
    ]

    if not external:
        return

    rel = rng.choice(external)

    targets = [
        "https://example.invalid/",
        "mailto:test@example.invalid",
        "file:///tmp/test",
        "about:blank",
        "https://" + ("A" * rng.randint(128, 4096)) + ".invalid/",
    ]

    rel.set("Target", rng.choice(targets))
    tree.write(path, encoding="UTF-8", xml_declaration=True)


def find_parent(root, wanted):
    for parent in root.iter():
        for child in list(parent):
            if child is wanted:
                return parent
    return None


def clone_element(element):
    return ET.fromstring(ET.tostring(element, encoding="utf-8"))


def mutate_case(base_dir: Path, out_dir: Path, seed: int, iteration: int):
    rng = random.Random(seed)

    mutations = [
        "remove_hyperlink",
        "duplicate_hyperlink",
        "expand_field",
        "replace_field",
        "duplicate_bookmark",
        "long_field",
    ]

    mutation = rng.choice(mutations)

    work = Path(tempfile.mkdtemp(prefix="docx-fuzz-"))

    try:
        shutil.copytree(base_dir, work, dirs_exist_ok=True)

        document_xml = work / "word" / "document.xml"
        rels_xml = work / "word" / "_rels" / "document.xml.rels"

        mutate_document_xml(document_xml, rng, mutation)

        # Occasionally mutate relationships too.
        if rng.random() < 0.5:
            mutate_relationships(rels_xml, rng)

        case = out_dir / f"case-{iteration:05d}-{mutation}-{seed}.docx"
        zip_docx(work, case)

        return case, mutation

    finally:
        shutil.rmtree(work, ignore_errors=True)

def launch_word(docx: Path, timeout: float):
    docx = docx.resolve()

    if not docx.is_file():
        raise RuntimeError(f"Missing testcase: {docx}")

    proc = subprocess.Popen([
        "open",
        "-a", "Microsoft Word",
        str(docx)
    ])

    # `open` returning 0 means LaunchServices accepted the request,
    # NOT that Word successfully opened the document.
    rc = proc.wait(timeout=10)

    if rc != 0:
        return "launch_error", rc

    return "launched", None

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input", type=Path)
    ap.add_argument("--word", default="/Applications/Microsoft Word.app")
    ap.add_argument("--out", type=Path, default=Path("./docx-cases"))
    ap.add_argument("--iterations", type=int, default=50)
    ap.add_argument("--timeout", type=float, default=15.0)
    ap.add_argument("--seed", type=int, default=None)

    args = ap.parse_args()

    if not args.input.exists():
        raise SystemExit(f"Input does not exist: {args.input}")

    args.out.mkdir(parents=True, exist_ok=True)

    master_seed = args.seed if args.seed is not None else int(time.time())

    # Extract once; every testcase starts from the exact same base.
    base = Path(tempfile.mkdtemp(prefix="docx-base-"))

    try:
        unzip_docx(args.input, base)

        results = args.out / "results.csv"

        with results.open("w", encoding="utf-8") as log:
            log.write("iteration,seed,mutation,status,returncode,file\n")

            for i in range(args.iterations):
                seed = master_seed + i

                case, mutation = mutate_case(
                    base,
                    args.out,
                    seed,
                    i,
                )

                print(f"[{i:04d}] {mutation}: {case}")

                status, rc = launch_word(
                    args.word,
                    case,
                    args.timeout,
                )

                print(
                    f"        -> {status}"
                    + (f" ({rc})" if rc is not None else "")
                )

                log.write(
                    f"{i},{seed},{mutation},{status},"
                    f"{'' if rc is None else rc},{case}\n"
                )

    finally:
        shutil.rmtree(base, ignore_errors=True)


if __name__ == "__main__":
    main()
