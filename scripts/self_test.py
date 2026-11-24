#!/usr/bin/env python3
"""Run portable regression and hostile-input tests for mao-endnote."""

from __future__ import annotations

import json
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


def main() -> int:
    skill_root = Path(__file__).resolve().parent.parent
    builder = skill_root / "scripts" / "endnote_portable.py"
    records_path = skill_root / "assets" / "open_access_records.json"
    with records_path.open("r", encoding="utf-8") as handle:
        base_records: List[Dict[str, Any]] = json.load(handle)
    checks: List[str] = []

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
