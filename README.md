# XLSX Literal Bridge | XLSX 字面桥

A local command-line companion for exact CSV reconciliation, accepting two explicitly mapped, simple transitional XLSX files and producing exact UTF-8 CSV plus a provenance manifest. It preserves true stored text (leading zeroes, whitespace, Unicode) rather than guessing displayed values. It does not reconcile, execute formulas, or support arbitrary Excel workbooks. Python 3.10+ standard library, tested Linux/Python 3.12; Windows, Office/WPS, macOS and real customer files unverified.

Download this repository (Code → Download ZIP and extract), or keep the [script](./xlsx_bridge.py) and two [synthetic examples](./samples) together. Try the synthetic examples with a new output directory:

```sh
python3 -B xlsx_bridge.py --left samples/left-text.xlsx --left-sheet "明细 L" --left-range B3:F10 --left-key B --left-key C --left-amount D --right samples/right-text.xlsx --right-sheet "核对R" --right-range A1:E7 --right-key C --right-key B --right-amount A --currency CNY --basis "same basis yuan stored lexeme" --ack-authorized-deidentified --ack-same-basis-major-unit --output my-new-output
```

Expected: left.csv 7 records and right.csv 6 records, 5 columns each, manifest.json and COMPLETE.txt. Use exact output column mapping in the manifest. Input keys must be text, not display-formatted numbers; default amount is text; formulas, hidden content, external links, macros, complex format, unsupported or over-limit structures are rejected. Numeric stored amount opt-in only after understanding CLI --help; never assume currency or business equivalence. Exit 0 complete, 2 refuse, 124 timeout, 130 cancel. Does not overwrite existing output.

**隐私与安全:** 只处理你有权处理且已脱敏的可信本地文件；清单与CSV包含原值、文件/表名、原坐标、哈希；不要公开或上传。CSV会保留以 =,+,-,@ 开头的字面原文，绝不能用 Excel/WPS 直接打开或粘贴进公式环境；工具不是任意恶意文件安全扫描器、通用转换器或对账结果。默认 32MiB/表，合计64MiB，16表/250000格，CSV每侧4MiB及10000数据行，拒绝超限，不应绕过。

Evidence: independent synthetic CLI 102/102, 4,028 cells; four real Linux runtime probes; 3 end-to-end DOM/Blob surrogate cases, 15,216 fields. Fresh sample output byte matched frozen synthetic gold. No GUI or real customer validation.
