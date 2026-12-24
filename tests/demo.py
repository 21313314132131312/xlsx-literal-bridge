#!/usr/bin/env python3
"""One-command replay demonstration using only the bundled fictional samples."""
import hashlib
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[1]
SAMPLES = ROOT / "samples"
PINS = {
    "left-text.xlsx": "3c3b921ee448a65c35fab19bd0b354e0362e759ca838dbdbe6c197d05811744b",
    "right-text.xlsx": "00b3b1965cb1ae15f6e49053a1091602ed777dfb3dc936c71f7a006682a14f25",
    "audit-plan.json": "3182bbdbb5c516bd99f56fd7773e3b9a93e6c60f00cb546af8c8ae5ae4ca9a45",
}
FILES = {"left.csv", "right.csv", "manifest.json", "COMPLETE.txt"}


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def checked(condition, message):
    if not condition:
        raise RuntimeError(message)


def run(args):
    return subprocess.run(
        [sys.executable, "-B", *map(str, args)],
        capture_output=True, text=True, timeout=160,
        cwd=ROOT,
    )


def check_pins():
    for name, expected in PINS.items():
        p = SAMPLES / name
        checked(p.is_file() and not p.is_symlink() and digest(p) == expected,
                "Bundled sample or approved plan does not match its pinned bytes")


def snapshot(directory):
    checked({p.name for p in directory.iterdir()} == FILES, "Unexpected output file set")
    return {name: digest(directory / name) for name in FILES}


def convert(plan, output):
    args = [ROOT / "xlsx_bridge.py"]
    for side in ("left", "right"):
        spec = plan[side]
        args += ["--" + side, SAMPLES / (side + "-text.xlsx"),
                 "--" + side + "-sheet", spec["sheet"],
                 "--" + side + "-range", spec["range"],
                 "--" + side + "-amount", spec["amount"]]
        for key in spec["keys"]:
            args += ["--" + side + "-key", key]
    args += ["--currency", plan["currency"], "--basis", plan["basis"],
             "--ack-authorized-deidentified", "--ack-same-basis-major-unit",
             "--output", output]
    checked(plan["ack_authorized_deidentified"] is True and
            plan["ack_same_basis_major_unit"] is True, "Plan approvals missing")
    result = run(args)
    checked(result.returncode == 0, "Conversion did not complete")
    snapshot(output)
    manifest = json.loads((output / "manifest.json").read_text(encoding="utf-8"))
    checked(manifest["status"] == "complete" and manifest["left"]["data_records"] == 7
            and manifest["right"]["data_records"] == 6, "Unexpected sample record counts")
    checked((output / "COMPLETE.txt").read_bytes() ==
            b"xlsx-literal-bridge/v1 complete\n", "Unexpected completion marker")
    print("Conversion: COMPLETE (left records 7; right records 6; output files 4)")


def audit(candidate, expected_exit, expected):
    before = snapshot(candidate)
    result = run([ROOT / "skills/xlsx-literal-audit/scripts/audit.py",
                  "--left", SAMPLES / "left-text.xlsx",
                  "--right", SAMPLES / "right-text.xlsx",
                  "--candidate", candidate, "--plan", SAMPLES / "audit-plan.json",
                  "--left-sha256", PINS["left-text.xlsx"],
                  "--right-sha256", PINS["right-text.xlsx"],
                  "--plan-sha256", PINS["audit-plan.json"]])
    checked(result.returncode == expected_exit and not result.stderr, "Unexpected audit exit")
    body = json.loads(result.stdout)
    checked(body == expected, "Unexpected audit counts")
    checked(snapshot(candidate) == before, "Audit modified candidate output")
    return body


def main():
    checked(len(sys.argv) == 1, "Usage: python3 -B tests/demo.py")
    check_pins()
    plan = json.loads((SAMPLES / "audit-plan.json").read_text(encoding="utf-8"))
    print("Fictional XLSX Literal Bridge demo; all temporary outputs are deleted.")
    print("Do not open or paste generated CSV into Excel/WPS or formula-enabled tools.")
    with tempfile.TemporaryDirectory(prefix="xlsx-literal-demo-") as work:
        folder = Path(work).resolve()
        correct = folder / "correct"
        convert(plan, correct)
        good = audit(correct, 0, {"status": "PASS", "matched": 4, "different": 0,
                                 "missing": 0, "extra": 0})
        print("Unchanged replay (exit 0):", json.dumps(good))

        # Simulate losing a leading zero in a fictional identifier AND refreshing its
        # own manifest hash/length; source-and-plan replay should still reject it.
        tampered = folder / "tampered"
        shutil.copytree(correct, tampered)
        csv = tampered / "left.csv"
        data = csv.read_bytes()
        checked(b'"0001"' in data, "Expected fictional token not found")
        csv.write_bytes(data.replace(b'"0001"', b'"1"', 1))
        manifest = tampered / "manifest.json"
        body = json.loads(manifest.read_text(encoding="utf-8"))
        body["left"]["csv_sha256"] = digest(csv)
        body["left"]["csv_bytes"] = csv.stat().st_size
        manifest.write_text(json.dumps(body, ensure_ascii=False, sort_keys=True), encoding="utf-8")
        bad = audit(tampered, 1, {"status": "DIFFERENT", "matched": 2, "different": 2,
                                  "missing": 0, "extra": 0})
        print("Tampered replay with refreshed candidate checksum (exit 1):", json.dumps(bad))
        check_pins()
    print("2/2 demo checks passed. Exact replay is not independent extraction or accounting verification.")


if __name__ == "__main__":
    try:
        main()
    except (OSError, RuntimeError, ValueError, KeyError, subprocess.SubprocessError):
        # No raw subprocess output, source paths or cell contents on failure.
        print("Demo stopped: a bundled input, conversion or replay check failed; no data printed.", file=sys.stderr)
        sys.exit(1)
