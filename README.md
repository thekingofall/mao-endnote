# mao-endnote

A standalone Agent Skill for checking and repairing **EndNote Cite While You Write (CWYW)** fields in Word manuscripts and generating portable recognition-test packages.

## Features

- **Manuscript checks**: Detects broken citation groups, zero record IDs, visible `INVALID CITATION` errors, inconsistent display labels and compact field encoding risks across multiple libraries.
- **Copy-only normalization**: Rewraps intact paired `EN.CITE` / `EN.CITE.DATA` payloads without replacing the source. The [manuscript guide](references/manuscript-repair.md) covers PMID insertion and recovery when records are missing.
- **Native EndNote CWYW Fields**: Generates OOXML `.docx` files with native `ADDIN EN.CITE` and `ADDIN EN.REFLIST` complex fields plus full Traveling Library metadata.
- **Portable Reference Exports**: Outputs clean `.enw` and `.ris` reference libraries with no local machine attachment paths.
- **Offline Structure Verifier**: Validates OOXML ZIP integrity, EndNote field pairing, record-number consistency, hidden spacing characters (`U+FEFF`, `U+2060`, `U+200B`), and punctuation placement rules.
- **Optional Windows Native Round-Trip Test**: Includes `scripts/verify_native_windows.ps1` to verify live Word + EndNote CWYW rebuilding on Windows.
- **Zero External Dependencies**: Core generator and verifier run on Python 3.8+ standard library only.

## Repository Structure

```text
mao-endnote/
├── SKILL.md                          # Agent Skill definition & usage guidelines
├── manifest.json                     # Skill metadata
├── agents/                           # Agent platform interface adapters
│   ├── interface.yaml
│   └── openai.yaml
├── assets/
│   └── open_access_records.json      # Built-in open-access reference pool
├── references/
│   ├── manuscript-repair.md          # Insertion, triage and donor recovery
│   ├── native-validation.md          # Windows Word + EndNote round-trip guide
│   └── reference-scan.md
├── scripts/
│   ├── endnote_portable.py           # Build, verify & normalize (stdlib Python 3.8+)
│   ├── self_test.py                  # Automated self-test suite
│   └── verify_native_windows.ps1     # Windows Word/EndNote COM verification script
├── evals/                            # Trigger evaluation cases & semantic config
└── reports/                          # Risk profile, system model, trigger eval
```

## Quick Start

### Install as an Agent Skill

Clone this repository into your agent skills directory (e.g., `~/.agents/skills/mao-endnote`, `~/.codex/skills/mao-endnote`, or `~/.claude/skills/mao-endnote`):

```bash
git clone https://github.com/thekingofall/mao-endnote.git ~/.agents/skills/mao-endnote
```

### Build a Portable CWYW Package

```bash
python scripts/endnote_portable.py build --output ./output_demo --count 3
```

Useful flags:
- `--seed <int>`: reproducible record selection
- `--offline`: skip open-access PDF downloads
- `--records-json <path>`: supply a custom records JSON matching `assets/open_access_records.json`

### Check a Manuscript Before Refreshing Citations

```bash
python scripts/endnote_portable.py verify latest.docx --manuscript
```

If `can_normalize` is true, write a new copy with repaired Base64 line wrapping and byte padding:

```bash
python scripts/endnote_portable.py normalize latest.docx --output corrected.docx
```

No output is written for an already clean input or a failed check. Missing records require an intact donor or library; normalization cannot recover them. An offline pass is not proof of a successful Word + EndNote update.

### Verify a Generated Test Package

```bash
python scripts/endnote_portable.py verify path/to/document.docx --expected-cites 3
```

### Run Self-Tests

```bash
python scripts/self_test.py
```

## Requirements

- **Generation & Offline Verification**: Python 3.8+ (standard library only)
- **Optional Native Round-Trip Verification**: Windows + Microsoft Word + EndNote CWYW with an open writable library
