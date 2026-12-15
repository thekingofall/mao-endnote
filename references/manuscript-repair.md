# Editable EndNote manuscripts

## Freeze the latest edits

Work on copies. Treat the user's latest file as the source for text, tracked changes, deletions, formatting, figures and comments. Use an older file only as a donor for verified records. Do not accept revisions or restore deleted passages as a side effect. Before opening a suspect file with automatic updates enabled, save an untouched copy and run:

```bash
python scripts/endnote_portable.py verify latest.docx --manuscript
```

The default verifier targets generated tests (one database, contiguous record numbers). Manuscript mode allows sparse IDs and multiple libraries. `unique_records` counts `(db-id, RecNum)` pairs, not unique papers. `cite_fields` counts citation groups; `cite_nodes` counts validated individual references, including repeats. `bibliography_entries` counts nonempty styled paragraphs. A merged group, a repeated paper and a removed citation have different effects on these totals. Supply `--expected-cites`, `--expected-cite-nodes`, `--expected-records` and `--expected-bibliography-entries` when independently known. Compare the bibliography against the cited papers, not just the totals.

The CLI checks complex fields in `word/document.xml`, a single formatted reference list and EndNote document variables. It does not reconcile footnotes, endnotes, other stories, tracked revisions, reference-list order or scientific relevance. Inspect these separately when present. Error indices are one-based primary fields, not displayed reference numbers. A failed verification returns 2.

## Choose the least invasive fix

1. **Only encoding is suspect** (`can_normalize: true`). Run `python scripts/endnote_portable.py normalize latest.docx --output corrected.docx` with a new filename. The command changes only affected paired `w:fldData` bodies, rechecks the copy and refuses other validation errors. A clean input returns `already_normalized` without writing. Keep the input until runtime testing is complete.
2. **Records are missing or disagree.** `RecNum=0`, `!!! INVALID CITATION !!!`, conflicting payloads or absent record data require investigation, not rewrapping. A visible error count may differ from the number of damaged groups. Do not refresh repeatedly. Compare the latest paragraph, neighboring intact citations, supported statement and any original PMID/DOI with an intact copy or the user's library. Match by verified identifiers, then title, author and year. Do not transfer local record numbers across databases. If several matches remain, report the location and ask for the intact source or a decision.
3. **Restore only confirmed references.** Preserve intentional merges, splits, reorderings and removals. Reinsert the confirmed records via CWYW where available, or transplant complete validated records into the correct group on a copy. Retain relevant citation modifiers, including locators and prefixes. Do not copy stale numbers or references to the donor's bookmarks. Repair or regenerate the bibliography and its cross-links in the same working copy. Never fill missing metadata with invented values.

## Insert citations from PMIDs

Map each requested placeholder to its supporting sentence. Resolve each PMID against PubMed and check title, authors, journal, year and DOI where available. Reuse an existing matching record by PMID or DOI after verifying identity. Flag disagreements or unsupported claims. Preserve placeholders unless the user requests their removal or replacement. Keep any retained marker outside all field boundaries so deleting it cannot cut a field. Prefer native EndNote insertion. A plain number, RIS import or pasted bibliography is not a live citation.

For an authorized OOXML edit, preserve split instructions and the original inline or compact representation. Do not re-encode unrelated fields. Compact groups have an outer `ADDIN EN.CITE` and nested `ADDIN EN.CITE.DATA`, each with data on its **begin** marker. Synchronize the full payload on both sides. Use `encode_field_data(payload_bytes)` in `scripts/endnote_portable.py`: UTF-8 EndNote XML, a single trailing NUL only for odd byte length, then Base64 lines of 76 characters with CRLF. Do not collapse to one long line. Compare decoded XML bytes rather than the spelling of Base64 padding. Retain each record's database key, `RecNum` and `record/rec-number` together. Never assign displayed bibliography numbers as record IDs.

## Before delivery

Recheck every field, not just new ones. Compare visible group labels with embedded `DisplayText`, cited identifiers, bibliography order, links, punctuation and superscripts. Check that no other text, images, comments or revisions changed. Look for visible invalid placeholders as well as hidden zero IDs. On a disposable copy, remove an ordinary marker beside a citation, save, reopen and recheck. For deletion within a group, use EndNote **Edit & Manage Citation(s)** rather than typing over the number.

If Word and EndNote are available, test **Update Citations and Bibliography** on a disposable copy and re-audit the saved result. Check surviving identities, deletions and renumbering. The bundled Windows probe is for generated test packages, not arbitrary manuscripts. Report `runtime_not_tested` if only offline checks or a WPS save/reopen were performed. A flattened reading copy is optional and must be labeled separately, never delivered as the editable master.
