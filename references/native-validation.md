# Native validation

Offline validation proves package structure and embedded EndNote metadata. A Word/EndNote round trip proves that the installed CWYW runtime executed and rebuilt a citation.

On Windows, open EndNote with a writable library, then run:

```powershell
powershell -ExecutionPolicy Bypass -File scripts/verify_native_windows.ps1 -InputPath <path-to-docx> -WorkPath <new-test-copy.docx>
```

The script locates the CWYW template, copies the document, replaces one citation result with a probe value, runs EndNote's bibliography-formatting macro, and verifies that the result was rebuilt while the citation and bibliography fields remained present.

Use these evidence labels exactly:

- `native_update_pass`: the script completed and CWYW replaced the probe result.
- `native_roundtrip_fail`: Word/CWYW ran but the round trip failed; report the returned error.
- `runtime_not_tested`: compatible Word, EndNote, an open writable library, or Windows automation was unavailable.

Keep the test document formatted. Converting it to temporary citations removes the embedded Traveling Library and makes later formatting dependent on the originating EndNote library.
