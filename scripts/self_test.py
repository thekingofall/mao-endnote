#!/usr/bin/env python3
"""Run portable regression and hostile-input tests for mao-endnote."""

from __future__ import annotations

import base64
import html
import json
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Sequence


def run(command: Sequence[str]) -> subprocess.CompletedProcess[str]:
    return subprocess.run(command, text=True, encoding="utf-8", errors="replace",
                          stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False)


def write_json(path: Path, value: Any) -> None:
    with path.open("w", encoding="utf-8", newline="\n") as handle:
        json.dump(value, handle, ensure_ascii=False, indent=2)
        handle.write("\n")


def require(condition: bool, message: str) -> None:
    if not condition:
        raise AssertionError(message)


def check_routes(root: Path) -> None:
    cases = json.loads((root / "evals/trigger_cases.json").read_text(encoding="utf-8"))
    config = json.loads((root / "evals/semantic_config.json").read_text(encoding="utf-8"))
    for group in ("should_trigger", "should_not_trigger", "near_neighbor"):
        for request in cases[group]:
            def matches(rule: Dict[str, Any]) -> bool:
                return any(phrase.casefold() in request.casefold() for phrase in rule["phrases"])

            veto = any(rule.get("exclusive") and matches(rule) for rule in config["negative_concepts"].values())
            score = sum(rule["weight"] for rule in config["positive_concepts"].values() if matches(rule))
            require((not veto and score >= cases["recommended_threshold"]) == (group == "should_trigger"),
                    f"phrase routing mismatch: {request}")


def check_manuscript(builder: Path, original: Path, temp: Path) -> None:
    cli = [sys.executable, "-I", "-S", "-B", str(builder)]
    with zipfile.ZipFile(original) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    document = parts["word/document.xml"].decode("utf-8")
    first = re.search(r'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText[^>]*>'
                      r' ADDIN EN.CITE (.*?)</w:instrText></w:r>', document)
    require(first is not None, "missing fixture field")
    payload = html.unescape(first.group(1)).encode("utf-8")
    payload += b" " * ((1 - len(payload)) % 6)
    encoded = base64.b64encode(payload + b"\x00").decode("ascii")
    wrapped = base64.encodebytes(payload + b"\x00").decode("ascii").replace("\n", "\r\n")

    def compact(outer: str, inner: str) -> str:
        def start(data: str, suffix: str) -> str:
            return (f'<w:r><w:fldChar w:fldCharType="begin"><w:fldData>{data}</w:fldData></w:fldChar></w:r>'
                    f'<w:r><w:instrText> ADDIN EN.CITE{suffix} </w:instrText></w:r>')
        return document.replace(first.group(), start(outer, "") + start(inner, ".DATA") +
                                '<w:r><w:fldChar w:fldCharType="end"/></w:r>', 1)

    def fixture(name: str, xml: str, settings: bytes = parts["word/settings.xml"]) -> Path:
        path = temp / (name + ".docx")
        with zipfile.ZipFile(path, "w") as archive:
            for part, content in {**parts, "word/document.xml": xml.encode("utf-8"),
                                  "word/settings.xml": settings}.items():
                archive.writestr(part, content)
        return path

    broken = fixture("unwrapped", compact(encoded, base64.b64encode(payload).decode("ascii")))
    before = broken.read_bytes()
    result = run(cli + ["verify", str(broken), "--manuscript"])
    require(result.returncode == 2 and json.loads(result.stdout)["noncanonical_fields"] == [1], result.stdout)
    output = temp / "normalized.docx"
    repaired = run(cli + ["normalize", str(broken), "--output", str(output)])
    require(repaired.returncode == 0 and broken.read_bytes() == before, repaired.stderr or repaired.stdout)
    with zipfile.ZipFile(output) as archive:
        for name, content in parts.items():
            expected = compact(wrapped, wrapped).encode("utf-8") if name == "word/document.xml" else content
            require(archive.read(name) == expected, f"unexpected change: {name}")
    require(run(cli + ["normalize", str(broken), "--output", str(broken)]).returncode != 0
            and broken.read_bytes() == before, "source overwritten")
    variant = wrapped.replace("A=\r\n", "B=\r\n")
    require(variant != wrapped and base64.b64decode(variant) == payload + b"\x00", "bad pad-bit fixture")
    good = fixture("word", compact(variant.replace("\r\n", "\n"), wrapped))
    skipped = temp / "unused.docx"
    result = run(cli + ["normalize", str(good), "--output", str(skipped)])
    require(result.returncode == 0 and not skipped.exists() and "already_normalized" in result.stdout, result.stdout)
    zero = base64.b64encode(payload.replace(b"<RecNum>1", b"<RecNum>0")).decode("ascii")
    for name, xml, reason in [
        ("zero", compact(zero, zero), "RecNum=0"),
        ("conflict", compact(encoded, zero), "conflicting EN.CITE"),
        ("visible", compact(encoded, encoded).replace("<w:t>[1]", "<w:t>!!! INVALID CITATION !!!", 1),
         "visible INVALID CITATION"),
        ("stale", compact(encoded, encoded).replace("<w:t>[1]", "<w:t>[9]", 1), "differs from embedded"),
    ]:
        result = run(cli + ["normalize", str(fixture(name, xml)), "--output", str(skipped)])
        require(result.returncode == 2 and reason in result.stdout and not skipped.exists(), name + result.stdout)
    second = re.sub(r'db-id="[^"]+"', 'db-id="second"', first.group())
    require(second != first.group(), "missing db-id")
    for tag in ("RecNum", "rec-number", "key"):
        second = second.replace(f"&gt;1&lt;/{tag}&gt;", f"&gt;3&lt;/{tag}&gt;")
    settings = parts["word/settings.xml"].replace(b"&lt;item&gt;1&lt;/item&gt;", b"", 1)
    mixed = fixture("mixed", document.replace(first.group(), second, 1), settings)
    strict = run(cli + ["verify", str(mixed)])
    flexible = run(cli + ["verify", str(mixed), "--manuscript", "--expected-records", "3"])
    require(strict.returncode == 2 and flexible.returncode == 0 and
            json.loads(flexible.stdout)["record_numbers"] == [2, 3], strict.stdout + flexible.stdout)


def main() -> int:
    skill_root = Path(__file__).resolve().parent.parent
    builder = skill_root / "scripts" / "endnote_portable.py"
    records_path = skill_root / "assets" / "open_access_records.json"
    with records_path.open("r", encoding="utf-8") as handle:
        base_records: List[Dict[str, Any]] = json.load(handle)
    checks: List[str] = []
    check_routes(skill_root)
    checks.append("local_trigger_phrases")

    with tempfile.TemporaryDirectory(prefix="mao-endnote-selftest-") as raw_temp:
        temp = Path(raw_temp)
        build_a = temp / "test.v1"
        build_b = temp / "repeat"
        common = [sys.executable, "-I", "-S", "-B", str(builder), "build",
                  "--offline", "--count", "3", "--seed", "12345"]
        first = run([*common, "--output", str(build_a)])
        second = run([*common, "--output", str(build_b)])
        require(first.returncode == 0, first.stderr or first.stdout)
        require(second.returncode == 0, second.stderr or second.stdout)
        require((temp / "test.v1.zip").is_file(), "dotted output did not retain its full name")
        require(not (temp / "test.zip").exists(), "legacy suffix replacement reappeared")
        manifest_a = json.loads((build_a / "manifest.json").read_text(encoding="utf-8"))
        manifest_b = json.loads((build_b / "manifest.json").read_text(encoding="utf-8"))
        ids_a = [item["id"] for item in manifest_a["records"]]
        ids_b = [item["id"] for item in manifest_b["records"]]
        require(ids_a == ids_b, "seeded selection is not reproducible")
        version = run([sys.executable, "-I", "-S", "-B", str(builder), "--version"])
        require(version.returncode == 0 and manifest_a["generator"] ==
                "mao-endnote/" + version.stdout.strip().rsplit(" ", 1)[-1], "wrong generator version")
        require(manifest_a["verification"]["status"] == "offline_structure_pass",
                "generated DOCX failed offline validation")
        checks.extend(["isolated_offline_build", "dotted_zip_name", "seed_reproducibility"])

        extracted = temp / "extracted"
        with zipfile.ZipFile(temp / "test.v1.zip") as archive:
            archive.extractall(extracted)
        verified = run([sys.executable, "-I", "-S", "-B", str(builder), "verify",
                        str(extracted / "EndNote_CWYW_Test.docx"), "--expected-cites", "3"])
        require(verified.returncode == 0, verified.stderr or verified.stdout)
        require(json.loads(verified.stdout)["status"] == "offline_structure_pass",
                "extracted DOCX failed verification")
        checks.append("zip_extract_and_verify")

        original_docx = extracted / "EndNote_CWYW_Test.docx"
        check_manuscript(builder, original_docx, temp)
        checks.extend(["paired_fldData_normalization_and_preservation", "native_padding_and_newlines",
                       "refuse_missing_conflicting_or_stale_citations", "strict_vs_manuscript_libraries"])
        for codepoint in (0xFEFF, 0x2060, 0x200B):
            for surface in ("result", "payload"):
                hidden = chr(codepoint)
                bad_docx = temp / f"hidden-{codepoint:x}-{surface}.docx"
                with zipfile.ZipFile(original_docx) as source, zipfile.ZipFile(bad_docx, "w") as target:
                    for member in source.infolist():
                        data = source.read(member.filename)
                        if member.filename == "word/document.xml":
                            marker = ("<w:t>[1]</w:t>" if surface == "result"
                                      else "&gt;[1]&lt;")
                            xml = data.decode("utf-8")
                            require(marker in xml, f"missing {surface} fixture marker")
                            xml = xml.replace(marker, marker.replace("[1]", hidden.join("[1]")), 1)
                            data = xml.encode("utf-8")
                        target.writestr(member, data)
                rejected = run([sys.executable, "-I", "-S", "-B", str(builder), "verify", str(bad_docx)])
                require(rejected.returncode == 2 and "hidden spacing characters" in rejected.stdout,
                        f"hidden character {codepoint:x} in {surface} passed validation: {rejected.stdout}")
        checks.append("reject_hidden_numeric_citation_spacing_in_results_and_payloads")

        period_run = "<w:r><w:t>。</w:t></w:r>"
        placement_cases = {
            "after_full_stop": (period_run, 2),
            "after_full_stop_split_runs": (
                period_run + '<w:r><w:t xml:space="preserve"> \ufeff\u2060\u200b </w:t><w:br/></w:r>', 2),
            "previous_paragraph_full_stop": (period_run + "</w:p><w:p>", 0),
        }
        for name, (prefix, expected_return) in placement_cases.items():
            fixture_docx = temp / f"{name}.docx"
            with zipfile.ZipFile(original_docx) as source, zipfile.ZipFile(fixture_docx, "w") as target:
                for member in source.infolist():
                    data = source.read(member.filename)
                    if member.filename == "word/document.xml":
                        marker = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                        xml = data.decode("utf-8")
                        require(marker in xml, "missing citation field fixture marker")
                        data = xml.replace(marker, prefix + marker, 1).encode("utf-8")
                    target.writestr(member, data)
            result = run([sys.executable, "-I", "-S", "-B", str(builder), "verify", str(fixture_docx)])
            require(result.returncode == expected_return, f"{name}: {result.stderr or result.stdout}")
            if expected_return:
                require("follows Chinese full stop" in result.stdout, "missing citation placement diagnostic")
        checks.append("citation_before_full_stop_across_runs_and_paragraph_boundaries")

        punctuated_records = [dict(base_records[0])]
        punctuated_records[0]["context_zh"] += "。 "
        punctuated_fixture = temp / "punctuated-context.json"
        write_json(punctuated_fixture, punctuated_records)
        punctuated_output = temp / "punctuated-context"
        result = run([sys.executable, "-I", "-S", "-B", str(builder), "build", "--offline",
                      "--count", "1", "--records-json", str(punctuated_fixture),
                      "--output", str(punctuated_output)])
        require(result.returncode == 0, result.stderr or result.stdout)
        with zipfile.ZipFile(punctuated_output / "EndNote_CWYW_Test.docx") as archive:
            xml = archive.read("word/document.xml").decode("utf-8")
        require('<w:t>[1]</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '<w:r><w:t>。</w:t></w:r>' in xml, "full stop must follow the complete citation field")
        checks.append("build_places_citation_before_existing_sentence_full_stop")

        hostile_cases = {
            "parent_path": ("pdf_filename", "../escape.pdf"),
            "windows_path": ("pdf_filename", "C:\\escape.pdf"),
            "unsafe_scheme": ("pdf_url", "file:///etc/passwd"),
            "metadata_newline": ("title", "Injected\n%0 Book"),
        }
        for name, (field, value) in hostile_cases.items():
            records = [dict(item) for item in base_records]
            records[0] = dict(records[0])
            records[0][field] = value
            fixture = temp / f"{name}.json"
            output = temp / f"hostile-{name}"
            write_json(fixture, records)
            rejected = run([sys.executable, "-I", "-S", "-B", str(builder), "build",
                            "--offline", "--count", "1", "--records-json", str(fixture),
                            "--output", str(output)])
            require(rejected.returncode == 1, f"{name} was not rejected: {rejected.stdout}")
            require(not output.exists(), f"{name} created an output directory")
            checks.append(f"reject_{name}")

        private_records = [dict(base_records[0])]
        private_records[0]["pdf_url"] = "https://127.0.0.1/private.pdf"
        private_fixture = temp / "private-url.json"
        private_output = temp / "private-url-output"
        write_json(private_fixture, private_records)
        private_result = run([sys.executable, "-I", "-S", "-B", str(builder), "build",
                              "--count", "1", "--records-json", str(private_fixture),
                              "--output", str(private_output)])
        require(private_result.returncode == 0, private_result.stderr or private_result.stdout)
        private_manifest = json.loads((private_output / "manifest.json").read_text(encoding="utf-8"))
        pdf_result = private_manifest["records"][0]["pdf"]
        require(pdf_result["status"] == "failed" and "non-public" in pdf_result["error"],
                "private HTTPS target was not blocked with diagnostics")
        checks.append("block_private_pdf_target")

        oversized = temp / "oversized.docx"
        with zipfile.ZipFile(oversized, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for index in range(1001):
                archive.writestr(f"member-{index}.txt", b"")
        rejected_zip = run([sys.executable, "-I", "-S", "-B", str(builder), "verify", str(oversized)])
        require(rejected_zip.returncode == 2, "oversized ZIP member set was not rejected")
        require("too many ZIP members" in rejected_zip.stdout, "ZIP rejection lacked diagnostics")
        checks.append("docx_zip_limits")

    print(json.dumps({"status": "self_test_pass", "checks": checks}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(json.dumps({"status": "self_test_fail",
                          "error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False),
              file=sys.stderr)
        raise SystemExit(1)
