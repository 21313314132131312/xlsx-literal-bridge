# XLSX Literal Bridge | XLSX 字面桥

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
