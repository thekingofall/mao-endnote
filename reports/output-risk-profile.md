# Output Risk Profile

Skill: `mao-endnote`

## Why This Exists

Generated skills often fail in small output details: generic headings, cluttered citations, fragile screenshots, weak Markdown rendering, or missing execution assumptions. This profile predicts the most likely output mistakes before the skill is used heavily.

## Matched Risk Families

### Markdown readability
- Matched keywords: md, table, doc
- Score: `3`

### Code and command safety
- Matched keywords: script, cli, command
- Score: `3`

### Citation and footnote clutter
- Matched keywords: citation, reference
- Score: `2`

## Likely Output Mistakes

- Tables can render as dense grids with weak hierarchy or poor mobile readability.
- Long bullets can make the output look complete while hiding the actual decision logic.
- Commands can omit environment assumptions, working directory, or rollback notes.
- Code snippets can look runnable while missing required inputs.
- Footnote markers or dense citation notes can interrupt the reading flow.
- Evidence can be over-attached to obvious statements and under-attached to risky claims.

## Output Constraints To Apply

- Use tables only when comparison is the main job; otherwise prefer compact cards or grouped bullets.
- Keep table cells short and move explanations below the table.
- Name the working directory, required inputs, and expected output for each command.
- Mark destructive or external side-effect operations explicitly.
- Attach citations only to claims that need evidence, not to every sentence.
- Group source notes at the end of a section when inline markers would hurt readability.

## Self-Repair Checks

- Preview whether each table still reads well when columns are narrow.
- Convert any table with paragraph-length cells into bullets or cards.
- Scan each command for cwd, input, output, and side-effect assumptions.
- Remove speculative error handling that is not tied to a real failure mode.
- Remove decorative citations that do not support a material claim.
- Move repeated source explanations into one compact source note.

## EndNote-specific risks

- `offline_structure_pass` can be overstated as proof that a particular Word/EndNote installation responded.
- Custom record filenames can escape the package directory; remote URLs can target local services or unsafe protocols.
- A valid package can still be incomplete when PDF hosts reject or redirect downloads.
- Converting citations to temporary form removes the Traveling Library needed for portable reformatting.
- Arbitrary DOCX inputs can consume excessive resources during ZIP/XML inspection.

Domain constraints: report the exact evidence labels, retain per-PDF diagnostics, accept only safe single-component `.pdf` names and public HTTPS download targets, bound DOCX archive inspection, keep the recognition document formatted, and retain ENW/RIS records without local attachment paths.

Domain self-repair: verify the generated DOCX independently, open the sibling ZIP, confirm the manifest version and selected-record count, exercise malicious custom-record fixtures, and reserve `native_update_pass` for a successful Word/CWYW round trip.

## Reviewer Note

Use this report before deepening the package and again before approving example outputs.
