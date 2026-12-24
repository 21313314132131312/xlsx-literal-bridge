# XLSX Literal Bridge — Keep IDs exact, verify the handoff / AI 表格保真与复验

**Catch silent changes in a text-only XLSX → CSV handoff.** The bundled [XLSX Literal Audit Agent Skill](./skills/xlsx-literal-audit/SKILL.md) replays an explicitly approved conversion using pinned source workbooks and a mapping plan. It rejects altered, incomplete or extra outputs, including a CSV whose altered checksum was written back into its own manifest. It is a companion to spreadsheet and AI workflows, not a replacement for Excel, pandas, or openpyxl.

```text
Synthetic output changed: 0001 → 1
Candidate manifest hash updated too
Internal manifest check: ACCEPT
Source + plan replay:   DIFFERENT (2 files)
```

The replay is deliberately limited to the same bundled bridge version, text-only amounts, and default limits. It verifies reproducibility, **not** independent extraction accuracy or accounting correctness.

## Try it in one command / 一键体验

Download this repository (Code → Download ZIP), extract it, and run from the extracted folder on Linux with Python 3.10+ (standard library only):

```sh
python3 -B tests/demo.py
```

The bundled fictional XLSX files and mapping plan are pinned. The demo creates temporary outputs, verifies all four unchanged files, then changes one fictional leading-zero identifier and refreshes the candidate manifest checksum. Replay still rejects the changed CSV and manifest (2/2 demo checks pass). It reports only counts and deletes its temporary outputs. No real workbook, API key, account, package installation, or upload is needed.

Do not open or paste generated CSV into Excel/WPS or formula-enabled environments. This demonstrates byte-for-byte replay, not independent extraction or accounting accuracy. Windows/macOS, Office/WPS, native agent installation and real users are not verified.

A local command-line companion for exact CSV reconciliation, accepting two explicitly mapped, simple transitional XLSX files and producing exact UTF-8 CSV plus a provenance manifest. It preserves true stored text (leading zeroes, whitespace, Unicode) rather than guessing displayed values. It does not reconcile, execute formulas, or support arbitrary Excel workbooks. Python 3.10+ standard library, tested Linux/Python 3.12; Windows, Office/WPS, macOS and real customer files unverified.

Download this repository (Code → Download ZIP and extract), or keep the [script](./xlsx_bridge.py) and two [synthetic examples](./samples) together. Try the synthetic examples with a new output directory:

```sh
python3 -B xlsx_bridge.py --left samples/left-text.xlsx --left-sheet "明细 L" --left-range B3:F10 --left-key B --left-key C --left-amount D --right samples/right-text.xlsx --right-sheet "核对R" --right-range A1:E7 --right-key C --right-key B --right-amount A --currency CNY --basis "same basis yuan stored lexeme" --ack-authorized-deidentified --ack-same-basis-major-unit --output my-new-output
```

Expected: left.csv 7 records and right.csv 6 records, 5 columns each, manifest.json and COMPLETE.txt. Use exact output column mapping in the manifest. Input keys must be text, not display-formatted numbers; default amount is text; formulas, hidden content, external links, macros, complex format, unsupported or over-limit structures are rejected. Numeric stored amount opt-in only after understanding CLI --help; never assume currency or business equivalence. Exit 0 complete, 2 refuse, 124 timeout, 130 cancel. Does not overwrite existing output.

**隐私与安全:** 只处理你有权处理且已脱敏的可信本地文件；清单与CSV包含原值、文件/表名、原坐标、哈希；不要公开或上传。CSV会保留以 =,+,-,@ 开头的字面原文，绝不能用 Excel/WPS 直接打开或粘贴进公式环境；工具不是任意恶意文件安全扫描器、通用转换器或对账结果。默认 32MiB/表，合计64MiB，16表/250000格，CSV每侧4MiB及10000数据行，拒绝超限，不应绕过。

Evidence: independent synthetic CLI 102/102, 4,028 cells; four real Linux runtime probes; 3 end-to-end DOM/Blob surrogate cases, 15,216 fields. Fresh sample output byte matched frozen synthetic gold. No GUI or real customer validation.

## Optional: take the synthetic CSVs into Offline CSV Reconcile / 联动对账

1. Run the command above. Check that `COMPLETE.txt` exists and the manifest status is `complete`; **do not open either CSV in Excel/WPS** (formula-like text is deliberately preserved).
2. From [Offline CSV Reconcile](https://github.com/21313314132131312/offline-csv-reconcile), download the raw `index.html` and open it locally in a desktop browser. Select `left.csv` and `right.csv` directly in that tool.
3. Select the first/second key and amount columns according to the manifest; for these fictional examples:
   - Left: 编号 (1), 渠道 (2); 金额 (3).
   - Right: 发票号 (3), 渠道号 (2); 实额 (1).
   - Key order matters; do not select columns by their position alone. Confirm the same currency and unit yourself. Generate the left-minus-right report.
4. Expected: all 13 records accounted for (7 left, 6 right), two trusted pairs (one equal, one different), 9 untrusted source records, trusted totals CNY 12.29 vs 12.28, difference 0.01. The two unique keys are `0001/A` and `0002/A`; duplicate keys, invalid values and unmatched records remain separate. Results cover only the selected columns, not accounting or settlement.
5. Export the service XLSX (Differences / Review / Scope) or full JSON. The XLSX stores values as text, not formulas. Cross-reference its CSV physical start line with `row_map.csv_start_line` in the manifest to find the original `xlsx_row`: quoted newlines mean CSV physical lines and workbook rows may differ. Do not publish source files, manifest, or reports containing sensitive data.

End-to-end evidence: previously downloaded exact public files, fresh Linux CLI run, and actual HTML embedded JS with a Node DOM/event substitute and captured Blob outputs. Independent synthetic oracle matched 13/13 checks, including the line mapping; three service workbook sheets had zero formula cells. Not a verified real two-file browser upload or real customer trial.

## Agent Skill: reproducible output verification / 智能体交付复验

On the fictional examples only, after running the conversion above:

```sh
sha256sum samples/left-text.xlsx samples/right-text.xlsx samples/audit-plan.json
```

Retain these three SHA-256 values and approved source basenames outside the output directory. Substitute each independently retained value for the matching placeholder: If those authorized inputs or candidate outputs are outside the directory from which you run the command, use absolute paths; `../` paths are refused with exit 2. Do not move or alter approved artifacts to bypass path checks.

```sh
python3 -B skills/xlsx-literal-audit/scripts/audit.py \
  --left samples/left-text.xlsx --right samples/right-text.xlsx \
  --candidate my-new-output --plan samples/audit-plan.json \
  --left-sha256 LEFT_PIN --right-sha256 RIGHT_PIN --plan-sha256 PLAN_PIN
```

Expected: `{"status":"PASS","matched":4,"different":0,"missing":0,"extra":0}`. The reviewer, not the candidate output, must authorize paths, mapping, source pins, currency and unit. Exit 1 means differences; exit 2 means refused, not verified. The read-only verifier reports counts/status and uses temporary local copies. Read the [skill contract](./skills/xlsx-literal-audit/SKILL.md) for limits and privacy boundaries. Requires Linux / Python 3.10+; tested on Linux / Python 3.12. Native agent installation and other platforms not tested.

### Actual comparisons / 实际对照，而不是宣传

A [reported Qwen-Agent issue](https://github.com/QwenLM/Qwen-Agent/issues/1135) described leading-zero identifiers lost during Excel-to-Markdown processing. We reproduced the default pandas **read** behavior with original synthetic inputs. [Anthropic's XLSX skill](https://github.com/anthropics/skills/blob/main/skills/xlsx/SKILL.md) covers broad spreadsheet work; [pandas documents explicit dtype and missing-value controls](https://pandas.pydata.org/docs/reference/api/pandas.read_excel.html). [Microsoft MarkItDown](https://github.com/microsoft/markitdown) is a general document conversion tool, not our narrow replay test.

| Same synthetic typed-cell reading contract (18 checks) | Correct |
| --- | ---: |
| pandas 2.2.3 defaults | 12/18 |
| pandas 2.2.3 dtype=object, keep_default_na=False | 16/18 |
| openpyxl 3.1.5, formula mode | 18/18 |

Run `python3 -B tests/compare-readers.py` if those libraries are already available. This is a local reader comparison, not a full Qwen-Agent, MarkItDown, or Anthropic agent benchmark. Existing libraries can preserve the text with appropriate configuration; our addition is a bounded output check, not a more accurate general reader.

```sh
python3 -B tests/compare-replay.py
```

| Eight synthetic handoff decisions | Correct |
| --- | ---: |
| Candidate manifest self-consistency recipe (source hashes, CSV hashes/lengths, expected file set and marker) | 6/8 |
| Independently pinned hashes of all four original outputs | 8/8 |
| Pinned source + plan replay | 8/8 |

### Real failure mode: literal text mistaken for missing data / 字面文本误判为空

A [MarkItDown user report](https://github.com/microsoft/markitdown/issues/2498) describes strings such as NA and NULL collapsing to missing values. A [separate report](https://github.com/microsoft/markitdown/issues/2728) concerns actual Excel error-typed cells. These are reported issues, not whole-product tests.

```sh
python3 -B tests/compare-literal-na.py
```

Tested on Linux with Python 3.12, pandas 2.2.3 and openpyxl 3.1.5 already available. The test makes temporary modified copies of the original pinned fictional workbooks: NA, explicit empty text (exported as blank), and NULL are three expected values. With `dtype=object` alone, pandas' default missing-value recognition treats all three as missing; adding `keep_default_na=False` preserves all 3/3, as does the bridge. This does not distinguish all missing versus empty Excel cell structures.

The pinned replay accepts the original four-file handoff and rejects both single-token changes (NA to blank or NULL to blank) even when the candidate's CSV checksum and length are refreshed: 3/3 synthetic audit decisions. A separate copy containing a true typed Excel error is refused with TYPE/exit 2 and no completion marker. This is deliberate: actual error-typed cells and formulas are outside the bridge's text-only contract. The test never edits the original samples, does not run MarkItDown or a complete AI agent, and is not evidence of accounting correctness or a general conversion advantage.

The weaker recipe accepts both a modified CSV with updated checksum and a misleading source-row claim. External output hashes work equally well here **when trusted output bytes already exist**; replay needs the approved source and plan instead. No universal competitor superiority or security guarantee. These are synthetic tests, not customer adoption. An independent synthetic review passed all 26 accept/reject decisions and read-only/privacy checks. Strict exit classification matched 25/26 predeclared expectations: the extra empty directory was safely refused as ERROR instead of DIFFERENT, as documented in the final contract.
