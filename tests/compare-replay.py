#!/usr/bin/env python3
"""Reproducible synthetic comparison: candidate self-check vs trusted output hashes vs source replay.
Run from a checkout with samples/ and skills/xlsx-literal-audit/scripts/audit.py.
No customer inputs or output data printed. Python 3.10+, Linux.
"""
import hashlib, json, pathlib, shutil, subprocess, sys, tempfile
ROOT=pathlib.Path(__file__).resolve().parents[1]
NAMES={"left.csv","right.csv","manifest.json","COMPLETE.txt"}
PLAN={"left":{"sheet":"明细 L","range":"B3:F10","keys":["B","C"],"amount":"D"},"right":{"sheet":"核对R","range":"A1:E7","keys":["C","B"],"amount":"A"},"currency":"CNY","basis":"same basis yuan stored lexeme","ack_authorized_deidentified":True,"ack_same_basis_major_unit":True}
def h(p): return hashlib.sha256(p.read_bytes()).hexdigest()
def jsonwrite(p,x): p.write_text(json.dumps(x,ensure_ascii=False,sort_keys=True),encoding="utf-8")
def run(argv):
    p=subprocess.run([sys.executable,"-B",*map(str,argv)],capture_output=True,text=True,timeout=160)
    return p.returncode,p.stdout,p.stderr
def self_check(p,L,R):
    """Explicit recipe only: file set/marker/schema, sources, CSV bytes + digest from candidate manifest."""
    try:
        if {x.name for x in p.iterdir()}!=NAMES: return False
        if (p/"COMPLETE.txt").read_bytes()!=b"xlsx-literal-bridge/v1 complete\n":return False
        m=json.loads((p/"manifest.json").read_text())
        return m["schema"]=="xlsx-literal-bridge/v1" and m["status"]=="complete" and all(
            m[s]["source_sha256"]==src and m[s]["source_sha256_after"]==src and
            m[s]["csv_sha256"]==h(p/(s+".csv")) and m[s]["csv_bytes"]==(p/(s+".csv")).stat().st_size
            for s,src in [("left",L),("right",R)])
    except (OSError,KeyError,ValueError,TypeError):return False
def pinned_check(p,pins):
    return {x.name for x in p.iterdir()}==NAMES and all(h(p/n)==pin for n,pin in pins.items())
def replace(p,old,new):
    v=p.read_bytes();assert old in v;p.write_bytes(v.replace(old,new,1))
def forge(p):
    replace(p/"left.csv",b'"0001"',b'"1"')
    m=json.loads((p/"manifest.json").read_text());m["left"]["csv_sha256"]=h(p/"left.csv");m["left"]["csv_bytes"]=(p/"left.csv").stat().st_size
    jsonwrite(p/"manifest.json",m)
def remap(p):
    m=json.loads((p/"manifest.json").read_text());m["left"]["row_map"][1]["xlsx_row"]=42;jsonwrite(p/"manifest.json",m)
def cases():
    return [
      ("unchanged",lambda p:None,True),
      ("lost-leading-zero",lambda p:replace(p/"left.csv",b'"0001"',b'"1"'),False),
      ("changed-amount",lambda p:replace(p/"left.csv",b'"12.30"',b'"12.31"'),False),
      ("csv-plus-self-consistent-manifest",forge,False),
      ("misleading-source-row",remap,False),
      ("missing-marker",lambda p:(p/"COMPLETE.txt").unlink(),False),
      ("extra-file",lambda p:(p/"extra.txt").write_text("synthetic"),False),
      ("wrong-marker",lambda p:(p/"COMPLETE.txt").write_text("done"),False),
    ]
def main():
    # No tests on real input; use the included synthetic workbooks.
    script=ROOT/"skills/xlsx-literal-audit/scripts/audit.py"
    if len(sys.argv)==2: script=pathlib.Path(sys.argv[1]).resolve()
    elif len(sys.argv)!=1:raise SystemExit("optional argument: path to candidate audit.py")
    bridge=script.with_name("xlsx_bridge.py")
    # Root test can be copied under tests/ in the public checkout.
    L,R=ROOT/"samples/left-text.xlsx",ROOT/"samples/right-text.xlsx"
    if not L.is_file() or not R.is_file():raise SystemExit("run from repository tests/ with synthetic samples")
    lp,rp=h(L),h(R)
    with tempfile.TemporaryDirectory(prefix="xlsx-replay-test-") as td:
        td=pathlib.Path(td);plan=td/"plan.json";jsonwrite(plan,PLAN);pp=h(plan);gold=td/"gold"
        args=[bridge]
        for side,src in (("left",L),("right",R)):
            b=PLAN[side];args += ["--"+side,src,"--"+side+"-sheet",b["sheet"],"--"+side+"-range",b["range"],"--"+side+"-amount",b["amount"]]
            for k in b["keys"]: args += ["--"+side+"-key",k]
        args += ["--currency",PLAN["currency"],"--basis",PLAN["basis"],"--ack-authorized-deidentified","--ack-same-basis-major-unit","--output",gold]
        assert run(args)[0]==0
        gp={n:h(gold/n) for n in NAMES}
        correct=[0,0,0]
        all_cases=cases()
        for i,(label,mutate,expected) in enumerate(all_cases):
            p=td/str(i);shutil.copytree(gold,p);mutate(p)
            c,stdout,stderr=run([script,"--left",L,"--right",R,"--candidate",p,"--plan",plan,"--left-sha256",lp,"--right-sha256",rp,"--plan-sha256",pp])
            report=json.loads(stdout);assert not stderr and c in (0,1) and report["status"]==("PASS" if c==0 else "DIFFERENT")
            answers=[self_check(p,lp,rp),pinned_check(p,gp),c==0]
            correct=[n+(v==expected) for n,v in zip(correct,answers)]
            print(label, "expected", "accept" if expected else "reject","self/pinned/replay",*("accept" if v else "reject" for v in answers))
        print("correct classifications:",dict(zip(["manifest-self-check","externally-pinned-output-hashes","source-and-plan-replay"],correct)), "of",len(all_cases))
        assert correct==[6,8,8],correct
        assert h(L)==lp and h(R)==rp and h(plan)==pp
if __name__=="__main__":main()
