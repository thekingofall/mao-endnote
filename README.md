# mao-endnote

A standalone Agent Skill for building and validating portable **EndNote Cite While You Write (CWYW)** Word (`.docx`) packages containing native `ADDIN EN.CITE` / `ADDIN EN.REFLIST` fields, embedded Traveling Library metadata, portable `.enw` / `.ris` reference files, optional open-access PDFs, and optional Windows Word/EndNote native round-trip verification.

## Features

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
│   ├── native-validation.md          # Windows Word + EndNote round-trip guide
│   └── reference-scan.md
├── scripts/
│   ├── endnote_portable.py           # Build & verify CLI (stdlib Python 3.8+)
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

### Verify an Existing DOCX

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
