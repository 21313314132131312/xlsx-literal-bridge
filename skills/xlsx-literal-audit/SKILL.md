---
name: xlsx-literal-audit
description: Deterministically replay the bundled text-only XLSX Literal Bridge on two externally approved, SHA-256-pinned local workbooks and an exact mapping plan, then compare the four candidate output files byte for byte. Use when auditing a conversion from this same bridge version, not when converting arbitrary Excel files.
---

# XLSX Literal Audit

Use Linux, Python 3.10+ standard library, local static authorized deidentified data only. The wrapper never treats candidate manifest claims as authorization or mapping. No dependence on network; no installation. Do not use a live or shared/mutating directory.

1. Obtain explicit authorization for both workbook paths, candidate output directory, mapping and business equivalence. The reviewer prepares a UTF-8 JSON plan with this exact shape (illustrative synthetic mapping):
   ```json
   {"left":{"sheet":"Sheet1","range":"A1:B2","keys":["A"],"amount":"B"},"right":{"sheet":"Sheet1","range":"A1:B2","keys":["A"],"amount":"B"},"currency":"USD","basis":"same basis in dollars","ack_authorized_deidentified":true,"ack_same_basis_major_unit":true}
   ```
   Set acknowledgments only on actual authorization. Keys are ordered exact column letters; one or two, matching count on both sides. This gate supports only the bundled bridge default limits and text_only (stored plain text amounts). It rejects numeric mode or custom plan fields.
2. The reviewer independently computes and retains exact SHA-256 pins outside the candidate directory, e.g. `sha256sum LEFT.xlsx RIGHT.xlsx PLAN.json`. Never regenerate trusted pins from an unapproved candidate. The external reviewer must fix the exact source basenames separately and verify them when running the audit; the SHA-256 pins verify file bytes, not names. Keep basenames unchanged because the bridge includes source names in its output.
3. Run from this skill directory. Use absolute paths for the two workbooks, plan and candidate directory if they are outside it. Paths containing `..` are rejected with exit 2, not an audit result. Keep the externally approved paths, basenames and pins unchanged:
   ```sh
   python3 -B scripts/audit.py --left LEFT.xlsx --right RIGHT.xlsx --candidate OUTPUT_DIR --plan PLAN.json --left-sha256 LEFT_PIN --right-sha256 RIGHT_PIN --plan-sha256 PLAN_PIN
   ```
   Output: exit 0 PASS (all four exact files match bytes); exit 1 DIFFERENT (missing, extra, or different bytes); exit 2 ERROR (invalid input, pins, unsafe file type, size, replay refusal or timeout). Reports counts only when comparison completed. Do not interpret ERROR as PASS. An extra ordinary file is DIFFERENT; any subdirectory, symbolic link, hard link, or other non-regular file is ERROR. Candidate is a single directory of regular files, at most 32 entries and 32 MiB total. Sources max 32 MiB each; plan max 16 KiB.
4. Report count and status, without values, filenames, sheet names, or hashes. A PASS proves reproducibility under this pinned plan and exact bundled extractor version, **not** correctness of the mapping, extractor or business result. Replay uses the same engine, not independent extraction; shared extractor errors can reproduce identically. Independently validate against authorized source text when correctness matters.

The wrapper reads pinned bytes, uses private temporary copies with original basenames and generates the replay in a private temporary directory; normal cleanup removes them. Process arguments and temporary files can be visible to privileged processes or other authorized host observers; this is not an OS-level privacy boundary. It does not write source inputs or candidate outputs, aside from ordinary OS read-access metadata. Mutation detection is best-effort and not race-safe. Trusted static filesystem and standard local Python only. Do not audit secrets, hostile files/processes, or untrusted runtime installations. The bridge's four artifacts may contain original values, names, coordinates and hashes; never upload or publish raw artifacts. Do not open literal CSV in spreadsheet software or paste into formula environments. No claim of Windows/macOS, Office/WPS or arbitrary XLSX compatibility.
