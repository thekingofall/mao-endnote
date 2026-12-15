---
name: mao-endnote
description: "Work with editable EndNote Cite While You Write (CWYW) fields in Word DOCX manuscripts. Use for inserting verified PMID citations, checking Traveling Library records, diagnosing INVALID CITATION after deletion or refresh, repairing paired EN.CITE.DATA fields, or building and testing portable EndNote recognition packages. 用于 EndNote 插入文献、修复引文域、删除后引用失效和识别测试。Exclude ENS editing, plugin installation, generic formatting, literature reviews and library import alone."
---

# EndNote CWYW manuscripts and recognition tests

For a manuscript, start with the latest edited DOCX, not a regenerated test package. Use Python 3.8+ (standard library) from this skill directory. Only a native runtime test requires Word and EndNote.

## Existing manuscript

Read [manuscript-repair.md](references/manuscript-repair.md) before inserting, changing or recovering citations. Preserve the original. Audit before editing and again after saving:

```bash
python scripts/endnote_portable.py verify latest.docx --manuscript
python scripts/endnote_portable.py normalize latest.docx --output corrected.docx
```

- For inspection only, run just `verify`. If an edit is requested, run `normalize` **only** for `can_normalize: true`. It fixes line wrapping and byte padding, not lost metadata. A clean input produces no output.
- If `invalid_citation_fields` or `visible_invalid_citations` is nonzero, stop before refreshing. Recover missing records from an intact earlier copy or verified library. Do not guess by citation number, replace the latest manuscript wholesale, or flatten fields.
- For PMID insertion, verify bibliographic identities, preserve unaffected fields and format new citations like adjacent ones. Use the reference workflow, not `build` or `normalize`, for insertion.
- Deliver a separate editable DOCX, list unresolved locations and report field, record and bibliography counts before/after plus the actual validation performed. Never share manuscripts, bibliographic inventories or local paths as skill examples.

## Build a recognition test

From this skill directory, run:

```bash
python scripts/endnote_portable.py build --output <new-output-directory> --count 3
```

Use `python3` or `py -3` when appropriate. The output directory must be new or empty. The command selects a reproducible random subset, attempts official open-access PDF downloads, writes DOCX/ENW/RIS files, validates the OOXML and Traveling Library, records diagnostics in `manifest.json`, and creates a sibling ZIP.

Options: `--seed <integer>` reproduces a selection; `--offline` skips downloads; `--records-json <path>` supplies records matching `assets/open_access_records.json`; `--require-pdfs` makes incomplete downloads return status 3 while retaining the package and diagnostics.

Keep ENW/RIS files free of local attachment paths. PDFs stay in `papers/` for attachment after import.

## Verify

The build verifies automatically. Recheck a moved or edited document with:

```bash
python scripts/endnote_portable.py verify <path-to-docx> --expected-cites 3
```

Interpret `offline_structure_pass` as consistent OOXML, native `ADDIN EN.CITE`/`ADDIN EN.REFLIST` fields, and matching Traveling Library metadata. Application response requires the optional native round trip in [native-validation.md](references/native-validation.md).

### Numeric citation display consistency

Check citation appearance across both retained and newly inserted paragraphs. Numeric clusters should contain continuous characters, such as `[29]` and `[6,25-28]`. Scan the visible field results and embedded `DisplayText` values for U+FEFF, U+2060 and U+200B; decode native `fldData` when present. Inserting these characters between every digit or bracket can produce expanded spacing or unexpected wrapping in Word/WPS. The verifier rejects hidden characters in numeric displays.

When an authorized document edit requires cleanup, synchronize the visible result and its embedded display text. Preserve the citation fields, record numbers, database keys and Traveling Library metadata. Keep non-citation text intact. Confirm field counts, citation identities and bibliography numbering after the edit.

Compare superscript, font, size, character spacing, scaling and paragraph alignment. Inspect single references, ranges, multi-reference clusters and citations near line/page endings in the reader's application when available. A successful structure check does not establish visual consistency; state which application was actually checked. Recheck after native citation updates. Do not flatten citations or insert hidden separators as a layout workaround.

### Citation placement before the full stop

For the user's Chinese manuscripts, place sentence-ending numeric citations immediately before the Chinese full stop: `……[12]。` or `……[12–15]。`. Keep the citation superscript and the full stop at the normal baseline, outside the EndNote field. Apply this rule to retained and newly inserted citations, including citations at line/page endings. Follow a different placement only when the user explicitly requests another publication style.

The verifier flags numeric EndNote fields preceded by `。` in the same paragraph, including intervening whitespace, hidden spacing characters and split Word runs. It checks field boundaries rather than searching individual text runs. Review quotations and English punctuation in context; abbreviations and decimal points require separate judgment. Visually check line/page breaks and recheck placement after a native citation update.

When a manuscript correction is authorized, move the complete citation field before the full stop while retaining its association with the supported statement. Preserve its metadata, superscript and bibliography linkage, then verify field counts and reference identities. The full stop remains ordinary text following the field.

## Deliver

For test packages, provide the DOCX and sibling ZIP. State selected papers, PDF status, `offline_structure_pass`, and `native_update_pass` or `runtime_not_tested`. Ask the recipient to click a citation in Word, open EndNote **Edit & Manage Citation(s)**, switch style, and run **Update Citations and Bibliography**.

Before delivery, preserve the formatted fields, confirm the ZIP opens, and ensure every claimed evidence state appears in command output or `manifest.json`.

After changing code, run `python scripts/self_test.py`. When changing activation wording, rerun the route cases in `evals/trigger_cases.json` with `evals/semantic_config.json`.
