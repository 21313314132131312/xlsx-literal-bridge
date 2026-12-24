#!/usr/bin/env python3
"""Replay the exact bounded text-only bridge against externally pinned materials."""
import argparse, hashlib, json, os, pathlib, re, signal, stat, subprocess, sys, tempfile

MIB=1024**2
SOURCE_CAP=32*MIB
PLAN_CAP=16384
OUTPUT_CAP=32*MIB
NAMES=frozenset(("left.csv","right.csv","manifest.json","COMPLETE.txt"))
BRIDGE_HASH="513ce613fd7224586d7718bc2649f8cf3147398f1999196ac20371c4eb649149"
class Invalid(Exception): pass
def require(c):
    if not c: raise Invalid()
def identity(s):
    return (s.st_dev,s.st_ino,s.st_mode,s.st_nlink,s.st_size,s.st_mtime_ns,s.st_ctime_ns)
def regular(s,cap):
    require(stat.S_ISREG(s.st_mode) and s.st_nlink==1 and 0<=s.st_size<=cap)
def absolute(raw):
    require(isinstance(raw,str) and raw and not any(ord(c)<32 or ord(c)==127 for c in raw))
    require(".." not in pathlib.Path(raw).parts)
    p=pathlib.Path(os.path.abspath(raw))
    for x in reversed(p.parents):
        require(stat.S_ISDIR(x.lstat().st_mode))
    require(not p.is_symlink())
    return p
def inside(parent,p):
    return p==parent or parent in p.parents
def read(p,s,cap):
    regular(s,cap)
    fd=os.open(p,os.O_RDONLY|os.O_NOFOLLOW|os.O_NONBLOCK)
    with os.fdopen(fd,"rb") as f:
        a=os.fstat(f.fileno());regular(a,cap)
        require(identity(a)==identity(s))
        out=f.read(s.st_size+1)
        require(len(out)==s.st_size and identity(os.fstat(f.fileno()))==identity(s))
    require(identity(p.lstat())==identity(s))
    return out
def digest(b):
    return hashlib.sha256(b).hexdigest()
def pin(b,h):
    require(re.fullmatch(r"[a-fA-F0-9]{64}",h) is not None and digest(b)==h.lower())
def unique(pairs):
    d={}
    for k,v in pairs:
        require(k not in d);d[k]=v
    return d
def parse_plan(b):
    d=json.loads(b.decode("utf-8"),object_pairs_hook=unique,parse_constant=lambda _:None)
    require(type(d) is dict and set(d)=={"left","right","currency","basis","ack_authorized_deidentified","ack_same_basis_major_unit"})
    require(d["ack_authorized_deidentified"] is True and d["ack_same_basis_major_unit"] is True)
    def txt(v):
        require(type(v) is str and 0<len(v)<=200 and not any(ord(c)<32 or ord(c)==127 for c in v))
        return v
    for k in ("currency","basis"):txt(d[k])
    for side in ("left","right"):
        x=d[side];require(type(x) is dict and set(x)=={"sheet","range","keys","amount"})
        for k in ("sheet","range","amount"):txt(x[k])
        require(type(x["keys"]) is list and len(x["keys"]) in (1,2))
        for k in x["keys"]:txt(k)
    require(len(d["left"]["keys"])==len(d["right"]["keys"]))
    return d
def scan(p):
    s=p.lstat();require(stat.S_ISDIR(s.st_mode))
    require(p!=pathlib.Path("/"))
    E={};total=0
    with os.scandir(p) as it:
        for e in it:
            require(len(E)<32)
            st=e.stat(follow_symlinks=False)
            regular(st,OUTPUT_CAP)
            total+=st.st_size;require(total<=OUTPUT_CAP)
            E[e.name]=st
    require(identity(p.lstat())==identity(s))
    return s,E
def unchanged(p,start):
    s,E=scan(p);a,A=start
    require(identity(s)==identity(a) and set(E)==set(A))
    require(all(identity(E[k])==identity(A[k]) for k in E))
def get_outputs(p,start):
    _,E=start;data={}
    for k in NAMES.intersection(E):
        data[k]=read(p/k,E[k],OUTPUT_CAP)
    unchanged(p,start)
    return data
class QuietParser(argparse.ArgumentParser):
    def error(self,message):raise Invalid()
def cli(argv):
    p=QuietParser(add_help=False,allow_abbrev=False)
    for k in ("left","right","candidate","plan","left-sha256","right-sha256","plan-sha256"):
        p.add_argument("--"+k,required=True)
    require(len(argv)==14 and len(set(argv[::2]))==7)
    return p.parse_args(argv)
def verify(argv):
    require(sys.platform.startswith("linux") and sys.version_info>=(3,10))
    a=cli(argv)
    left,right,plan,candidate=[absolute(getattr(a,k)) for k in ("left","right","plan","candidate")]
    require(left.suffix.lower()==right.suffix.lower()==".xlsx")
    require(candidate!=pathlib.Path("/") and all(not inside(candidate,x) for x in (left,right,plan)))
    paths=[left,right,plan];ss=[p.lstat() for p in paths]
    require(len({(s.st_dev,s.st_ino) for s in ss})==3)
    for s,cap in zip(ss,[SOURCE_CAP,SOURCE_CAP,PLAN_CAP]):regular(s,cap)
    start=scan(candidate)
    L,R,P=[read(p,s,cap) for p,s,cap in zip(paths,ss,[SOURCE_CAP,SOURCE_CAP,PLAN_CAP])]
    pin(L,a.left_sha256);pin(R,a.right_sha256);pin(P,a.plan_sha256)
    d=parse_plan(P)
    bridge=absolute(str(pathlib.Path(__file__).parent/"xlsx_bridge.py"))
    pin(read(bridge,bridge.lstat(),MIB),BRIDGE_HASH)
    # Trusted static inputs. Freeze approved source bytes under original base names
    # because basename is part of the bridge output; paths themselves are not output.
    with tempfile.TemporaryDirectory(prefix="xlsx-audit-",dir="/tmp") as raw:
        temp=pathlib.Path(raw)
        args=[sys.executable,"-I","-B",str(bridge)]
        for side,p,data in (("left",left,L),("right",right,R)):
            dest=temp/side;dest.mkdir(mode=0o700)
            f=dest/p.name
            with f.open("xb") as fp:fp.write(data)
            args.append("--"+side+"="+str(f))
            for k in ("sheet","range","amount"):args.append("--"+side+"-"+k+"="+d[side][k])
            for k in d[side]["keys"]:args.append("--"+side+"-key="+k)
        out=temp/"replay"
        args.extend(["--currency="+d["currency"],"--basis="+d["basis"],"--ack-authorized-deidentified","--ack-same-basis-major-unit","--numeric-amount-policy=text_only","--output="+str(out)])
        env={"PATH":"/usr/bin:/bin","LANG":"C.UTF-8","TMPDIR":str(temp)}
        proc=subprocess.Popen(args,stdin=subprocess.DEVNULL,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,cwd=temp,env=env,start_new_session=True)
        try:
            require(proc.wait(timeout=145)==0)
        finally:
            if proc.poll() is None:
                os.killpg(proc.pid,signal.SIGKILL);proc.wait()
        replay_start=scan(out)
        require(set(replay_start[1])==NAMES)
        gold=get_outputs(out,replay_start)
        actual=get_outputs(candidate,start)
        for p,s,cap,h in zip(paths,ss,[SOURCE_CAP,SOURCE_CAP,PLAN_CAP],[a.left_sha256,a.right_sha256,a.plan_sha256]):
            require(identity(p.lstat())==identity(s))
            pin(read(p,s,cap),h)
        names=set(start[1])
        missing=len(NAMES-names);extra=len(names-NAMES)
        different=sum(actual[k]!=gold[k] for k in actual)
        same=len(actual)-different
        errors=missing+extra+different
        return (1 if errors else 0,{"status":"DIFFERENT" if errors else "PASS","matched":same,"different":different,"missing":missing,"extra":extra})
def main():
    try:code,out=verify(sys.argv[1:])
    except (Exception,KeyboardInterrupt):code,out=2,{"status":"ERROR"}
    print(json.dumps(out,separators=(",",":")));return code
if __name__=="__main__":sys.exit(main())
