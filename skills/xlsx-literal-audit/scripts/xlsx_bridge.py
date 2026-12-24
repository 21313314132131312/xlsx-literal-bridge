#!/usr/bin/env python3
"""Local narrow XLSX literal bridge; no Office, network, execution or float extraction."""
import argparse, collections, csv, hashlib, io, json, math, multiprocessing as mp
import os, pathlib, re, shutil, signal, stat, struct, sys, tempfile, time
import xml.etree.ElementTree as ET
import zipfile, zlib

VERSION="1.0"
MIB=1024**2
DEFAULTS={"max_file_bytes":32*MIB,"max_total_input_bytes":64*MIB,"max_zip_members":256,
"max_member_bytes":32*MIB,"max_expanded_bytes":96*MIB,"max_inflate_ratio":500,
"max_sheets":16,"max_stored_cells":250000,"max_shared_strings":250000,
"max_text_bytes":32*MIB,"max_xml_depth":64,"max_csv_bytes":4*MIB,
"max_rows":10000,"max_columns":128,"max_cells":250000,"max_output_bytes":32*MIB,
"timeout_seconds":120}
NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG="http://schemas.openxmlformats.org/package/2006/relationships"
CT="http://schemas.openxmlformats.org/package/2006/content-types"
CORE="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC="http://purl.org/dc/elements/1.1/"
DCT="http://purl.org/dc/terms/"
DCMI="http://purl.org/dc/dcmitype/"
XSI="http://www.w3.org/2001/XMLSchema-instance"
APP="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
DRAW="http://schemas.openxmlformats.org/drawingml/2006/main"
XML="http://www.w3.org/XML/1998/namespace"
ALLOWED_NS={NS,REL,PKG,CT,CORE,DC,DCT,DCMI,XSI,APP,VT,DRAW,XML}
WS="\u0009\u000a\u000b\u000c\u000d\u0020\u00a0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u2028\u2029\u202f\u205f\u3000\ufeff"
TYPES={"shared_text","inline_text","shared_empty_text","inline_empty_text","inline_no_payload","absent_blank","stored_blank","stored_empty_v","number_explicit","number_implicit"}
BLANKS={"inline_empty_text","shared_empty_text","inline_no_payload","absent_blank","stored_blank","stored_empty_v"}
STORED_TEXT={"shared_text","inline_text","shared_empty_text","inline_empty_text"}
NUM={"number_explicit","number_implicit"}
AMT=re.compile(r"-?[0-9]{1,30}(?:\.[0-9]{1,2})?")
NUMAMT=re.compile(r"-?(?:0|[1-9][0-9]*)(?:\.[0-9]{1,2})?")
GENERAL_NUM=re.compile(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?")
MARKER=b"xlsx-literal-bridge/v1 complete\n"

class Refuse(Exception):
    def __init__(self, code, reason, side="", coordinate=""):
        self.code, self.reason, self.side, self.coordinate=code,reason,side,coordinate
    def __str__(self):
        return " ".join(x for x in (self.code,self.side,self.coordinate,self.reason) if x)
def need(test, code, reason):
    if not test: raise Refuse(code,reason)
def sha(b): return hashlib.sha256(b).hexdigest()
def q(n,ns=NS):return "{"+ns+"}"+n
def local(t):return t.rsplit("}",1)[-1]
def attrs(e,allowed=()):
    need(set(e.attrib)<=set(allowed),"STRUCTURE","unsupported XML attribute")
def clean_children(e,tag):
    need(all(c.tag==q(tag) for c in e),"STRUCTURE","unexpected XML child")
def no_payload(e):
    need(not len(e) and not (e.text or "").strip(),"STRUCTURE","unexpected XML payload")
def container(e):
    need(not(e.text or "").strip() and all(not(c.tail or "").strip() for c in e),"STRUCTURE","non-whitespace structural XML text")
def singletons(e, names):
    attrs(e);container(e)
    seen={}
    for c in e:
        need(c.tag in {q(n) for n in names} and local(c.tag) not in seen,"STRUCTURE","unsupported or duplicate XML child")
        seen[local(c.tag)]=c
    return seen
def uint(s, maxval=2**31-1):
    need(isinstance(s,str) and re.fullmatch(r"0|[1-9][0-9]*",s) and len(s)<=10,"STRUCTURE","bad unsigned integer")
    v=int(s);need(v<=maxval,"STRUCTURE","unsigned integer outside limit")
    return v
def zero(e,k):
    need(e.get(k,"0") in ("0","false"),"STRUCTURE","hidden, outlined or non-default structure")
def positive(s):
    try: return bool(re.fullmatch(r"[0-9]+(?:\.[0-9]+)?",s or "") and float(s)>0 and math.isfinite(float(s)))
    except (ValueError,OverflowError):return False
def truth(s): return s in ("1","true")
def check_text(v, max_meta=None):
    need("\r" not in v and not re.search(r"_x[0-9a-f]{4}_",v,re.I),"TEXT","CR or reserved OOXML escape")
    need(all(ord(c) in (9,10) or 0x20<=ord(c)<=0xd7ff or 0xe000<=ord(c)<=0xfffd or 0x10000<=ord(c)<=0x10ffff for c in v),"TEXT","invalid XML character")
    need(len(v.encode("utf-16-le"))//2<=32767 and v.count("\n")<=253,"TEXT","text cell length or LF limit")
    if max_meta is not None:
        need(len(v)<=max_meta and not any(ord(c)<32 or ord(c)==127 for c in v),"TEXT","unsafe or overlong metadata")
    return v
def colnum(s):
    need(isinstance(s,str) and re.fullmatch(r"[A-Z]{1,3}",s),"SCOPE","expected uppercase Excel column")
    n=0
    for ch in s:n=n*26+ord(ch)-64
    need(1<=n<=16384,"SCOPE","column outside Excel limits")
    return n
def colstr(n):
    s=""
    while n:n,m=divmod(n-1,26);s=chr(65+m)+s
    return s
def cellpos(s):
    m=re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]{0,6})",s or "")
    need(m is not None,"SCOPE","invalid A1 cell coordinate")
    c,r=colnum(m[1]),int(m[2]);need(r<=1048576,"SCOPE","row outside Excel limits")
    return r,c
def rect(s, strict=True):
    a=s.split(":") if isinstance(s,str) else []
    if not strict and len(a)==1:a*=2
    need(len(a)==2,"SCOPE","expected closed A1 rectangle")
    (r,c),(rr,cc)=map(cellpos,a)
    need(r<=rr and c<=cc,"SCOPE","inverted rectangle")
    if strict:need(r<rr and c<cc,"SCOPE","requires header and data, at least two columns")
    return r,c,rr,cc

def abs_path(raw, code, exists=True):
    # No symbolic path components, even if final leaf absent.
    need(bool(raw) and "\x00" not in raw,"FILE","invalid path")
    need(".." not in pathlib.Path(raw).parts,code,"parent traversal not accepted")
    p=pathlib.Path(os.path.abspath(raw))
    chain=list(reversed(p.parents))+[p]
    for i,x in enumerate(chain):
        try:info=x.lstat()
        except FileNotFoundError:
            need(i==len(chain)-1 and not exists,code,"missing path or parent")
            return p
        except OSError:raise Refuse(code,"path inaccessible")
        need(not stat.S_ISLNK(info.st_mode) and not (getattr(info,"st_file_attributes",0)&0x400),code,"symbolic link or reparse point")
        if i<len(chain)-1:need(stat.S_ISDIR(info.st_mode),code,"parent is not a directory")
    if not exists:raise Refuse(code,"target already exists")
    return p
def snapshot(raw, cap):
    p=abs_path(raw,"FILE")
    need(p.suffix.lower()==".xlsx","FILE","requires .xlsx extension")
    need(stat.S_ISREG(p.lstat().st_mode),"FILE","not a regular file")
    try:
        f=os.open(p,os.O_RDONLY|getattr(os,"O_NOFOLLOW",0)|getattr(os,"O_NONBLOCK",0)|getattr(os,"O_BINARY",0))
        with os.fdopen(f,"rb") as fp:
            s=os.fstat(fp.fileno())
            need(stat.S_ISREG(s.st_mode),"FILE","not a regular file")
            need(s.st_size<=cap,"RESOURCE","input file byte cap")
            data=fp.read(cap+1);s2=os.fstat(fp.fileno())
        p2=p.lstat()
        ident=lambda x:(x.st_dev,x.st_ino,x.st_size,x.st_mtime_ns,x.st_ctime_ns)
        need(ident(s)==ident(s2)==ident(p2) and len(data)==s.st_size,"SOURCE_CHANGED","input changed during snapshot")
        need(len(data)<=cap,"RESOURCE","input byte cap")
        return p,data,(s.st_dev,s.st_ino),ident(s)
    except Refuse:raise
    except OSError:raise Refuse("FILE","source cannot be read safely")
def known_part(n):
    return n in {"[Content_Types].xml","_rels/.rels","docProps/core.xml","docProps/app.xml","xl/workbook.xml","xl/_rels/workbook.xml.rels","xl/styles.xml","xl/sharedStrings.xml"} or bool(re.fullmatch(r"xl/(?:worksheets/sheet|theme/theme)[1-9][0-9]*\.xml",n))
def zip_parts(data,L):
    # Require canonical ZIP32, contiguous records, no extras or comments; explicitly
    # compare compressed stream consumption and local/central metadata.
    try:
        need(len(data)>=22 and data[-22:-18]==b"PK\x05\x06","ZIP","missing canonical ZIP32 end")
        sig,disk,cdisk,ndisk,n,sz,off,comment=struct.unpack_from("<4s4H2LH",data,len(data)-22)
        need(not disk and not cdisk and n==ndisk and not comment and n!=65535 and off+sz==len(data)-22,"ZIP","multi-disk, ZIP64 or malformed central directory")
        need(n<=L["max_zip_members"],"RESOURCE","ZIP member count cap")
        need(n>0,"ZIP","empty archive")
        z=zipfile.ZipFile(io.BytesIO(data))
        infos=z.infolist();need(len(infos)==n,"ZIP","ZIP member count mismatch")
        parts={};seen=set();interval=[];total=0;pos=off
        for info in infos:
            need(pos+46<=off+sz and data[pos:pos+4]==b"PK\x01\x02","ZIP","malformed central record")
            vals=struct.unpack_from("<4s6H3L5H2L",data,pos)
            _,made,version,flag,method,tm,dt,crc,cs,us,nl,el,cl,ds,ia,ea,lo=vals
            nameb=data[pos+46:pos+46+nl]
            need(pos+46+nl+el+cl<=off+sz and el==0 and cl==0 and ds==0 and version<=20 and cs!=0xffffffff and us!=0xffffffff and lo!=0xffffffff,"ZIP","unsupported central extras or ZIP64")
            pos+=46+nl+el+cl
            name=nameb.decode("ascii")
            need(name==info.orig_filename==info.filename and name not in parts and name.casefold() not in seen,"ZIP","duplicate or invalid member name")
            need(re.fullmatch(r"[A-Za-z0-9_./\[\]-]+",name) and not name.startswith("/") and all(x not in ("",".","..") for x in name.split("/")),"ZIP","unsafe member path")
            need(known_part(name),"STRUCTURE","unsupported OOXML member")
            seen.add(name.casefold())
            mode=(ea>>16)&0xffff;need(stat.S_IFMT(mode) in (0,stat.S_IFREG) and not ea&0x10,"ZIP","non-regular member")
            need(flag&~(0x800|0x8|0x6)==0 and method in (0,8) and (method==8 or not(flag&6)),"ZIP","encrypted or unsupported ZIP flags/method")
            need(info.header_offset==lo and info.file_size==us and info.compress_size==cs and info.CRC==crc,"ZIP","central metadata mismatch")
            need(us<=L["max_member_bytes"],"RESOURCE","expanded member byte cap")
            total+=us;need(total<=L["max_expanded_bytes"],"RESOURCE","expanded workbook cap")
            if us>MIB:need(cs>0 and us<=cs*L["max_inflate_ratio"],"RESOURCE","ZIP inflate ratio cap")
            need(lo+30<=off and data[lo:lo+4]==b"PK\x03\x04","ZIP","invalid local header")
            _,lv,lf,lm,lt,ld,lc,lcs,lus,ln,le=struct.unpack_from("<4s5H3L2H",data,lo)
            st=lo+30+ln+le;end=st+cs
            need(le==0 and data[lo+30:lo+30+ln]==nameb and (lv,lf,lm,lt,ld)==(version,flag,method,tm,dt) and end<=off,"ZIP","local/central mismatch")
            if flag&8:
                need((lc,lcs,lus) in ((0,0,0),(crc,cs,us)),"ZIP","local descriptor metadata mismatch")
                if data[end:end+4]==b"PK\x07\x08":end+=4
                need(end+12<=off and struct.unpack_from("<3L",data,end)==(crc,cs,us),"ZIP","bad data descriptor");end+=12
            else:need((lc,lcs,lus)==(crc,cs,us),"ZIP","local/central length or CRC mismatch")
            interval.append((lo,end))
            chunk=data[st:st+cs]
            if method==0:raw=chunk
            else:
                obj=zlib.decompressobj(-15);raw=obj.decompress(chunk,min(us,L["max_member_bytes"])+1)
                need(obj.eof and not obj.unused_data and not obj.unconsumed_tail,"ZIP","deflate stream truncated or trailing bytes")
            need(len(raw)==us and zlib.crc32(raw)&0xffffffff==crc,"ZIP","member CRC or length mismatch")
            parts[name]=raw
        need(pos==off+sz,"ZIP","central tail mismatch")
        last=0
        for a,b in sorted(interval):
            need(a==last,"ZIP","local overlap or unrecognized record");last=b
        need(last==off,"ZIP","unexpected ZIP padding")
        return parts
    except Refuse:raise
    except (OSError,ValueError,UnicodeError,struct.error,zlib.error,zipfile.BadZipFile,NotImplementedError,RuntimeError):raise Refuse("ZIP","invalid ZIP32")

def parse_xml(data,L,cell_data=False):
    if cell_data:need(b"\r" not in data,"TEXT","literal CR in worksheet/sharedStrings XML")
    try:
        tx=data.decode("utf-8-sig","strict")
        need(not re.search(r"<!\s*(?:DOCTYPE|ENTITY)\b",tx,re.I),"STRUCTURE","DTD/entity declaration forbidden")
        dm=re.match(r"\s*<\?xml[^?]*encoding\s*=\s*(['\"])(.*?)\1",tx,re.I)
        if dm:need(dm[2].lower() in ("utf-8","ascii","us-ascii"),"STRUCTURE","unsupported XML encoding")
        need(not re.search(r"<\?(?!xml\s)",tx,re.I),"STRUCTURE","XML processing instruction forbidden")
        depth=0;root=None
        for ev,obj in ET.iterparse(io.StringIO(tx),events=("start","end","start-ns")):
            if ev=="start-ns":need(obj[1] in ALLOWED_NS,"STRUCTURE","unknown XML namespace")
            elif ev=="start":
                depth+=1;need(depth<=L["max_xml_depth"],"RESOURCE","XML depth cap")
                if root is None:root=obj
            else:depth-=1
        need(root is not None,"STRUCTURE","empty XML")
        return root
    except Refuse:raise
    except (ET.ParseError,UnicodeError,ValueError):raise Refuse("STRUCTURE","malformed UTF-8 XML")
def passive_tree(e, ns, allow, edges=None):
    for x in e.iter():
        n=local(x.tag);need(x.tag==q(n,ns) and n in allow,"STRUCTURE","unsupported passive XML element")
        attrs(x,allow[n])
        if edges is not None:
            need(all(local(y.tag) in edges.get(n,()) for y in x),"STRUCTURE","unsupported passive XML nesting")
            container(x)
def mime_for(p):
    pre="application/vnd.openxmlformats-officedocument."
    return {"xl/workbook.xml":pre+"spreadsheetml.sheet.main+xml","xl/styles.xml":pre+"spreadsheetml.styles+xml","xl/sharedStrings.xml":pre+"spreadsheetml.sharedStrings+xml","docProps/core.xml":"application/vnd.openxmlformats-package.core-properties+xml","docProps/app.xml":pre+"extended-properties+xml"}.get(p) or (pre+"spreadsheetml.worksheet+xml" if p.startswith("xl/worksheets/") else pre+"theme+xml" if p.startswith("xl/theme/") else None)
def target_path(t,base):
    need(isinstance(t,str) and t and not t.startswith("//") and not any(c in t for c in "\\:%?#") and all(x not in ("",".","..") for x in t.lstrip("/").split("/")),"STRUCTURE","unsafe internal relationship target")
    v=t[1:] if t.startswith("/") else base+t
    need(known_part(v),"STRUCTURE","unknown relationship target")
    return v
def rels(e,base,parts,types):
    need(e.tag==q("Relationships",PKG),"STRUCTURE","relationship root")
    attrs(e);container(e);out={};targets=set()
    for a in e:
        need(a.tag==q("Relationship",PKG),"STRUCTURE","unknown relationship element")
        attrs(a,("Id","Type","Target","TargetMode"));no_payload(a)
        need(a.get("TargetMode","Internal")=="Internal","STRUCTURE","external relationship")
        typ=a.get("Type");rid=a.get("Id");p=target_path(a.get("Target"),base)
        need(rid and rid not in out and re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.-]*",rid) and p not in targets and p in parts,"STRUCTURE","relationship ID or linkage mismatch")
        need(typ in types and types[typ](p),"STRUCTURE","unsupported relationship type or target")
        out[rid]=(p,typ);targets.add(p)
    return out
def ct_check(e,parts):
    need(e.tag==q("Types",CT),"STRUCTURE","content type root");attrs(e);container(e)
    overrides={};defaults={}
    for a in e:
        no_payload(a)
        if a.tag==q("Default",CT):
            attrs(a,("Extension","ContentType"));ext=a.get("Extension");m=a.get("ContentType")
            need(ext in ("xml","rels") and ext not in defaults and m==("application/xml" if ext=="xml" else "application/vnd.openxmlformats-package.relationships+xml"),"STRUCTURE","unsupported default content type")
            defaults[ext]=m
        elif a.tag==q("Override",CT):
            attrs(a,("PartName","ContentType"));p=a.get("PartName","")
            need(p.startswith("/") and p[1:] in parts and p[1:] not in overrides and mime_for(p[1:]) is not None and mime_for(p[1:])==a.get("ContentType"),"STRUCTURE","invalid content type override")
            overrides[p[1:]]=a.get("ContentType")
        else:raise Refuse("STRUCTURE","unknown content type")
    expected={p for p in parts if mime_for(p)}
    need(set(overrides)==expected and "rels" in defaults,"STRUCTURE","content type/member coverage mismatch")

# Static passive XML element/attribute allowlists (no relationship attrs, links or extensions).
THEME={
"theme":"name","themeElements":"","clrScheme":"name","fontScheme":"name","fmtScheme":"name","dk1":"","dk2":"","lt1":"","lt2":"",
"accent1":"","accent2":"","accent3":"","accent4":"","accent5":"","accent6":"","hlink":"","folHlink":"","sysClr":"lastClr val","srgbClr":"val","majorFont":"","minorFont":"","latin":"typeface","ea":"typeface","cs":"typeface","font":"script typeface","fillStyleLst":"","lnStyleLst":"","effectStyleLst":"","bgFillStyleLst":"","solidFill":"","gradFill":"rotWithShape","gsLst":"","gs":"pos","schemeClr":"val","tint":"val","shade":"val","satMod":"val","alpha":"val","lin":"ang scaled","path":"path","fillToRect":"b l r t","ln":"algn cap cmpd w","prstDash":"val","effectStyle":"","effectLst":"","outerShdw":"blurRad dir dist rotWithShape","scene3d":"","camera":"prst","lightRig":"dir rig","rot":"lat lon rev","sp3d":"","bevelT":"h w","objectDefaults":"","extraClrSchemeLst":""}
def metadata(part,e):
    if part.startswith("xl/theme/"):
        need(e.tag==q("theme",DRAW),"STRUCTURE","theme root")
        passive_tree(e,DRAW,{k:v.split() for k,v in THEME.items()});return
    if part=="docProps/core.xml":
        need(e.tag==q("coreProperties",CORE),"STRUCTURE","core metadata root");attrs(e);container(e)
        permitted={q(n,CORE) for n in ("category","contentStatus","lastModifiedBy","lastPrinted","revision","version","keywords")} | {q(n,DC) for n in ("creator","description","identifier","language","subject","title")} | {q(n,DCT) for n in ("created","modified")}
        seen=set()
        for c in e:
            need(c.tag in permitted and c.tag not in seen and not len(c),"STRUCTURE","unknown core metadata")
            attrs(c,(q("type",XSI),) if c.tag in (q("created",DCT),q("modified",DCT)) else ());seen.add(c.tag)
        return
    need(e.tag==q("Properties",APP),"STRUCTURE","application metadata root");attrs(e);container(e)
    simple={"Application","AppVersion","Company","Manager","DocSecurity","ScaleCrop","LinksUpToDate","SharedDoc","HyperlinksChanged","TotalTime","HeadingPairs","TitlesOfParts","Pages","Words","Characters","CharactersWithSpaces","Lines","Paragraphs","PresentationFormat","Template"}
    for c in e:
        need(local(c.tag) in simple and c.tag==q(local(c.tag),APP),"STRUCTURE","unsupported application metadata")
        attrs(c)
        if local(c.tag)=="DocSecurity":need((c.text or "").strip() in ("","0"),"STRUCTURE","document protection metadata")
        if local(c.tag)=="SharedDoc":need((c.text or "").strip() in ("","0","false"),"STRUCTURE","shared document metadata")
        if local(c.tag) in ("HeadingPairs","TitlesOfParts"):
            for x in c:
                passive_tree(x,VT,{"vector":("size","baseType"),"variant":(),"lpstr":(),"i4":(),"lpwstr":()})
        else:need(not len(c),"STRUCTURE","metadata child unsupported")

def styles(e):
    if e is None:return [0]
    need(e.tag==q("styleSheet"),"STRUCTURE","style root")
    c=singletons(e,["numFmts","fonts","fills","borders","cellStyleXfs","cellXfs","cellStyles","dxfs","tableStyles","colors"])
    for n in ("numFmts","dxfs"):
        if n in c:attrs(c[n],("count",));container(c[n]);need(len(c[n])==0 and c[n].get("count","0")=="0","STRUCTURE","custom number/differential formats forbidden")
    if "tableStyles" in c:
        a=c["tableStyles"];attrs(a,("count","defaultTableStyle","defaultPivotStyle"));container(a);need(not len(a) and a.get("count","0")=="0","STRUCTURE","custom table styles forbidden")
    passive={
        "fonts":{"fonts":"count","font":"","name":"val","sz":"val","family":"val","charset":"val","scheme":"val","color":"rgb indexed auto theme tint","b":"val","i":"val","u":"val","strike":"val","vertAlign":"val","outline":"val","shadow":"val","condense":"val","extend":"val"},
        "fills":{"fills":"count","fill":"","patternFill":"patternType","fgColor":"rgb indexed auto theme tint","bgColor":"rgb indexed auto theme tint"},
        "borders":{"borders":"count","border":"diagonalUp diagonalDown outline","left":"style","right":"style","top":"style","bottom":"style","diagonal":"style","vertical":"style","horizontal":"style","start":"style","end":"style","color":"rgb indexed auto theme tint"},
        "colors":{"colors":"","indexedColors":"","rgbColor":"rgb","mruColors":"","color":"rgb indexed auto theme tint"}}
    counts={}
    for name in passive:
        if name in c:
            elem=c[name];edges={"fonts":{"font"},"font":set(passive["fonts"])-{"fonts","font"},"fills":{"fill"},"fill":{"patternFill"},"patternFill":{"fgColor","bgColor"},"borders":{"border"},"border":{"left","right","top","bottom","diagonal","vertical","horizontal","start","end"},"colors":{"indexedColors","mruColors"},"indexedColors":{"rgbColor"},"mruColors":{"color"}}
            edges.update({x:{"color"} for x in ("left","right","top","bottom","diagonal","vertical","horizontal","start","end")})
            passive_tree(elem,NS,{k:v.split() for k,v in passive[name].items()},edges)
            if name!="colors":
                counts[name]=len(elem);need(counts[name]>0 and uint(elem.get("count",str(len(elem))))==len(elem),"STRUCTURE","passive style count mismatch")
    def xf(a,base=False):
        need(a.tag==q("xf"),"STRUCTURE","unknown xf")
        attrs(a,("numFmtId","fontId","fillId","borderId","xfId","applyNumberFormat","applyFont","applyFill","applyBorder","applyAlignment","applyProtection","quotePrefix","pivotButton"));container(a)
        for j in ("font","fill","border"):
            i=uint(a.get(j+"Id","0"));need(i<counts.get(j+"s",1),"STRUCTURE","style component index")
        ident=uint(a.get("numFmtId","0"));need(ident<164,"STRUCTURE","custom numFmt index")
        need(a.get("xfId","0")=="0","STRUCTURE","non-default style base")
        need(a.get("applyNumberFormat","1") in ("0","1","true","false") and not (ident!=0 and a.get("applyNumberFormat") in ("0","false")),"STRUCTURE","ambiguous number format inheritance")
        zero(a,"applyProtection");zero(a,"pivotButton")
        for child in a:
            need(child.tag==q("alignment"),"STRUCTURE","unsupported style child")
            attrs(child,("horizontal","vertical","textRotation","wrapText","shrinkToFit","indent","relativeIndent","justifyLastLine","readingOrder"));no_payload(child)
        need(len(a)<=1,"STRUCTURE","duplicate alignment")
        if base:need(ident==0,"STRUCTURE","non-neutral base number format")
        return ident
    def list_xfs(name):
        if name not in c:return [0]
        a=c[name];attrs(a,("count",));container(a)
        need(len(a)>0 and uint(a.get("count",str(len(a))))==len(a),"STRUCTURE","xf list count")
        return [xf(x,name=="cellStyleXfs") for x in a]
    b=list_xfs("cellStyleXfs");need(len(b)==1,"STRUCTURE","ambiguous multiple base styles")
    vals=list_xfs("cellXfs");need(vals[0]==0,"STRUCTURE","non-neutral default cell format")
    if "cellStyles" in c:
        a=c["cellStyles"];attrs(a,("count",));container(a)
        need(len(a)<=1 and uint(a.get("count",str(len(a))))==len(a),"STRUCTURE","non-default cell styles")
        for x in a:
            need(x.tag==q("cellStyle"),"STRUCTURE","unsupported cellStyle");attrs(x,("name","xfId","builtinId","hidden","customBuiltin"));no_payload(x)
            need(x.get("xfId","0")=="0" and x.get("builtinId","0")=="0","STRUCTURE","non-default cell style");zero(x,"hidden");zero(x,"customBuiltin")
    return vals

def txt_node(e):
    need(e.tag==q("t") and len(e)==0,"STRUCTURE","rich or non-plain text")
    attrs(e,(q("space",XML),));need(e.get(q("space",XML),"default") in ("default","preserve"),"STRUCTURE","unknown XML space")
    return check_text(e.text or "")
def shared(e,L):
    if e is None:return []
    need(e.tag==q("sst"),"STRUCTURE","shared strings root")
    attrs(e,("count","uniqueCount"));container(e)
    need(len(e)<=L["max_shared_strings"],"RESOURCE","shared strings cap")
    if "uniqueCount" in e.attrib:need(uint(e.get("uniqueCount"))==len(e),"STRUCTURE","shared strings uniqueCount")
    if "count" in e.attrib:need(uint(e.get("count"))>=len(e),"STRUCTURE","shared strings count")
    out=[]
    for c in e:
        need(c.tag==q("si") and len(c)==1,"STRUCTURE","rich/phonetic/shared string structure");attrs(c);container(c)
        out.append(txt_node(c[0]))
    return out
WORKBOOK_PASSIVE={"fileVersion":"appName lastEdited lowestEdited rupBuild codeName","workbookProtection":"","workbookPr":"date1904 defaultThemeVersion showObjects filterPrivacy promptedSolutions showInkAnnotation backupFile saveExternalLinkValues updateLinks publishItems checkCompatibility autoCompressPictures refreshAllConnections","bookViews":"","workbookView":"visibility minimized showHorizontalScroll showVerticalScroll showSheetTabs xWindow yWindow windowWidth windowHeight tabRatio firstSheet activeTab autoFilterDateGrouping","calcPr":"calcId calcMode fullCalcOnLoad forceFullCalc refMode iterate iterateCount iterateDelta fullPrecision calcCompleted calcOnSave concurrentCalc concurrentManualCount","definedNames":""}
def sheets(e,wr,L):
    need(e.tag==q("workbook"),"STRUCTURE","workbook root")
    c=singletons(e,["fileVersion","workbookPr","workbookProtection","bookViews","sheets","definedNames","calcPr"])
    need("sheets" in c,"STRUCTURE","missing sheets")
    for n,x in c.items():
        if n=="sheets":continue
        passive_tree(x,NS,{k:v.split() for k,v in WORKBOOK_PASSIVE.items()},{"bookViews":{"workbookView"}})
        if n in ("definedNames","workbookProtection"):need(not len(x) and not (x.text or "").strip(),"STRUCTURE","defined names or workbook protection forbidden")
        if n=="workbookPr":
            need(x.get("date1904","0") in ("0","false"),"STRUCTURE","1904 date system outside scope")
        if n=="bookViews":
            for a in x:need(a.tag==q("workbookView") and a.get("visibility","visible")=="visible","STRUCTURE","hidden workbook view")
    a=c["sheets"];attrs(a);container(a);need(1<=len(a)<=L["max_sheets"],"RESOURCE","sheet count cap")
    out={};ids=set();targets=set();names=set()
    for x in a:
        need(x.tag==q("sheet"),"STRUCTURE","unknown sheet element");attrs(x,("name","sheetId","state",q("id",REL)));no_payload(x)
        n=x.get("name","");check_text(n,31)
        need(n and not re.search(r"[\[\]:*?/\\]",n) and n.casefold() not in names,"STRUCTURE","invalid/ambiguous sheet name")
        need(x.get("state","visible")=="visible","STRUCTURE","hidden sheet")
        i=uint(x.get("sheetId"));rid=x.get(q("id",REL))
        need(i>0 and i not in ids and rid in wr and wr[rid][1]==REL+"/worksheet" and wr[rid][0] not in targets,"STRUCTURE","sheet linkage mismatch")
        names.add(n.casefold());ids.add(i);targets.add(wr[rid][0]);out[n]=wr[rid][0]
    need(targets=={p for p,t in wr.values() if t==REL+"/worksheet"},"STRUCTURE","orphan worksheet")
    return out
SHEET_PASSIVE={
"sheetPr":"syncHorizontal syncVertical syncRef transitionEvaluation transitionEntry published codeName filterMode enableFormatConditionsCalculation",
"tabColor":"rgb indexed auto theme tint","outlinePr":"applyStyles summaryBelow summaryRight showOutlineSymbols","pageSetUpPr":"autoPageBreaks fitToPage",
"dimension":"ref","sheetViews":"","sheetView":"windowProtection showFormulas showGridLines showRowColHeaders showZeros rightToLeft tabSelected showRuler showOutlineSymbols defaultGridColor showWhiteSpace view topLeftCell colorId zoomScale zoomScaleNormal zoomScaleSheetLayoutView zoomScalePageLayoutView workbookViewId",
"pane":"xSplit ySplit topLeftCell activePane state","selection":"pane activeCell activeCellId sqref",
"sheetFormatPr":"baseColWidth defaultColWidth defaultRowHeight customHeight zeroHeight thickTop thickBottom outlineLevelRow outlineLevelCol",
"pageMargins":"left right top bottom header footer","printOptions":"horizontalCentered verticalCentered headings gridLines gridLinesSet",
"pageSetup":"paperSize scale firstPageNumber fitToWidth fitToHeight pageOrder orientation usePrinterDefaults blackAndWhite draft cellComments useFirstPageNumber errors horizontalDpi verticalDpi copies"}
def parse_sheet(e,sst,fmts,L,budget,selected=False,selection=None,policy="text_only"):
    need(e.tag==q("worksheet"),"STRUCTURE","worksheet root")
    c=singletons(e,["sheetPr","dimension","sheetViews","sheetFormatPr","cols","sheetData","pageMargins","printOptions","pageSetup"])
    need("sheetData" in c,"STRUCTURE","missing sheetData")
    for n,a in c.items():
        if n in ("sheetData","cols"):continue
        passive_tree(a,NS,{k:v.split() for k,v in SHEET_PASSIVE.items()},{"sheetPr":{"tabColor","outlinePr","pageSetUpPr"},"sheetViews":{"sheetView"},"sheetView":{"pane","selection"}})
        if n=="sheetPr":zero(a,"filterMode");zero(a,"transitionEvaluation");zero(a,"transitionEntry")
        if n=="dimension":rect(a.get("ref",""),False)
        if n=="sheetFormatPr":
            for k in ("zeroHeight","outlineLevelRow","outlineLevelCol"):zero(a,k)
            for k in ("defaultRowHeight","defaultColWidth","baseColWidth"):
                if k in a.attrib:need(positive(a.get(k)),"STRUCTURE","zero or invalid default row/column dimensions")
        if n=="sheetViews":
            for x in a:
                need(x.tag==q("sheetView"),"STRUCTURE","invalid sheet view")
                zero(x,"windowProtection");zero(x,"showFormulas")
                need(x.get("showZeros","1") not in ("0","false"),"STRUCTURE","hidden zero display")
        if n=="sheetPr":
            for x in a:
                if x.tag==q("outlinePr"):zero(x,"applyStyles")
    if "cols" in c:
        a=c["cols"];attrs(a);container(a);interval=[]
        for x in a:
            need(x.tag==q("col"),"STRUCTURE","unknown column definition");attrs(x,("min","max","width","style","hidden","bestFit","customWidth","phonetic","outlineLevel","collapsed"));no_payload(x)
            lo,hi=uint(x.get("min"),16384),uint(x.get("max"),16384)
            need(1<=lo<=hi and x.get("style","0")=="0","STRUCTURE","invalid or non-default column style")
            for k in ("hidden","outlineLevel","collapsed","phonetic"):zero(x,k)
            if "width" in x.attrib:need(positive(x.get("width")),"STRUCTURE","zero/invalid column width")
            interval.append((lo,hi))
        last=0
        for a,b in sorted(interval):need(a>last,"STRUCTURE","overlapping column definitions");last=b
    a=c["sheetData"];attrs(a);container(a);rows=set();cells={};outside=0
    for row in a:
        need(row.tag==q("row"),"STRUCTURE","non-row sheetData")
        attrs(row,("r","spans","s","customFormat","ht","hidden","customHeight","outlineLevel","collapsed","thickTop","thickBot","ph"));container(row)
        ri=uint(row.get("r"),1048576);need(ri>0 and ri not in rows,"STRUCTURE","duplicate/invalid row");rows.add(ri)
        for k in ("hidden","outlineLevel","collapsed","customFormat","ph"):zero(row,k)
        need(row.get("s","0")=="0","STRUCTURE","non-default row style")
        if "ht" in row.attrib:need(positive(row.get("ht")),"STRUCTURE","zero/invalid row height")
        positions=set()
        for x in row:
            need(x.tag==q("c"),"STRUCTURE","unexpected worksheet cell")
            coord=x.get("r","")
            try:r,col=cellpos(coord)
            except Refuse:raise Refuse("STRUCTURE","invalid cell coordinate")
            need(r==ri and col not in positions,"STRUCTURE","duplicate or conflicting cell coordinate");positions.add(col)
            budget["cells"]+=1;need(budget["cells"]<=L["max_stored_cells"],"RESOURCE","actual stored cell cap")
            try:
                attrs(x,("r","s","t"));container(x)
                fm=uint(x.get("s","0"));need(fm<len(fmts),"STRUCTURE","invalid cell style index");fmt=fmts[fm]
                t=x.get("t","n");need(t in ("n","s","inlineStr"),"TYPE","unsupported cell type")
                v="";typ=""
                if t=="inlineStr":
                    need(len(x)<=1,"STRUCTURE","conflicting inline values")
                    if not len(x):typ="inline_no_payload"
                    else:
                        i=x[0];need(i.tag==q("is") and len(i)==1,"STRUCTURE","complex inline text or formula");attrs(i);container(i)
                        v=txt_node(i[0]);typ="inline_text" if v else "inline_empty_text"
                else:
                    need(len(x)<=1,"STRUCTURE","conflicting numeric/shared values")
                    if len(x):
                        vv=x[0];need(vv.tag==q("v") and not len(vv),"STRUCTURE","formula or unsupported cell payload");attrs(vv);v=vv.text or ""
                    if t=="s":
                        need(len(x)==1,"STRUCTURE","missing shared-string index");i=uint(v);need(i<len(sst),"STRUCTURE","shared-string index out of range")
                        v=sst[i];typ="shared_text" if v else "shared_empty_text"
                    elif not v:typ="stored_empty_v" if len(x) else "stored_blank"
                    else:typ="number_explicit" if "t" in x.attrib else "number_implicit"
                if typ in NUM:
                    need(fmt in (0,1,2),"NUMBER_POLICY","unsupported numeric display format")
                    if not selected:need(GENERAL_NUM.fullmatch(v) is not None,"TYPE","invalid unselected numeric lexeme")
                else:need(fmt in (0,49),"STRUCTURE","ambiguous text or blank number format")
                if typ not in NUM:
                    budget["text"]+=len(v.encode("utf8"));need(budget["text"]<=L["max_text_bytes"],"RESOURCE","parsed text byte cap")
                if selected:
                    r0,c0,r1,c1=selection
                    if r0<=r<=r1 and c0<=col<=c1:cells[(r,col)]=(v,typ,fmt)
                    elif typ in STORED_TEXT or typ in NUM:raise Refuse("SCOPE","stored value outside selected rectangle")
                    else:outside+=1
            except Refuse as ee:
                ee.coordinate=coord;raise
    return cells,outside

def load_workbook(data,L,sheet,selection,policy):
    parts=zip_parts(data,L)
    required={"[Content_Types].xml","_rels/.rels","xl/workbook.xml","xl/_rels/workbook.xml.rels"}
    need(required<=parts.keys(),"STRUCTURE","missing required OOXML parts")
    roots={p:parse_xml(b,L,p.startswith("xl/worksheets/") or p=="xl/sharedStrings.xml") for p,b in parts.items()}
    ct_check(roots["[Content_Types].xml"],parts)
    rt={REL+"/officeDocument":lambda p:p=="xl/workbook.xml",PKG+"/metadata/core-properties":lambda p:p=="docProps/core.xml",REL+"/extended-properties":lambda p:p=="docProps/app.xml"}
    wt={REL+"/worksheet":lambda p:p.startswith("xl/worksheets/"),REL+"/styles":lambda p:p=="xl/styles.xml",REL+"/sharedStrings":lambda p:p=="xl/sharedStrings.xml",REL+"/theme":lambda p:p.startswith("xl/theme/")}
    rr=rels(roots["_rels/.rels"],"",parts,rt);wr=rels(roots["xl/_rels/workbook.xml.rels"],"xl/",parts,wt)
    need(sum(t==REL+"/officeDocument" for _,t in rr.values())==1,"STRUCTURE","missing unique workbook link")
    for typ in (REL+"/styles",REL+"/sharedStrings",REL+"/theme"):
        need(sum(t==typ for _,t in wr.values())<=1,"STRUCTURE","duplicate workbook relation type")
    linked={p for p,_ in rr.values()}|{p for p,_ in wr.values()}|{"[Content_Types].xml","_rels/.rels","xl/_rels/workbook.xml.rels"}
    need(linked==parts.keys(),"STRUCTURE","orphan OOXML part")
    for p in parts:
        if p.startswith("docProps/") or p.startswith("xl/theme/"):metadata(p,roots[p])
    ss=sheets(roots["xl/workbook.xml"],wr,L);need(sheet in ss,"SCOPE","exact sheet not found")
    fmt=styles(roots.get("xl/styles.xml"));sst=shared(roots.get("xl/sharedStrings.xml"),L)
    budget={"cells":0,"text":sum(len(v.encode("utf8")) for v in sst)}
    need(budget["text"]<=L["max_text_bytes"],"RESOURCE","shared text byte cap")
    cells={};outside=0
    for n,p in ss.items():
        a,b=parse_sheet(roots[p],sst,fmt,L,budget,n==sheet,selection,policy)
        if n==sheet:cells,outside=a,b
    return cells,outside,len(ss)-1

def build_side(args,side,L,snap):
    path,data,ident,_=snap
    try:
        sheet=getattr(args,side+"_sheet");check_text(path.name,255);check_text(sheet,31)
        sel=rect(getattr(args,side+"_range"));r0,c0,r1,c1=sel
        nrow=r1-r0;ncol=c1-c0+1;ncells=(nrow+1)*ncol
        need(nrow<=L["max_rows"] and ncol<=L["max_columns"] and ncells<=L["max_cells"],"RESOURCE","selected rectangle cap")
        keys=[colnum(x) for x in getattr(args,side+"_key")];amount=colnum(getattr(args,side+"_amount"))
        need(len(keys) in (1,2) and len(set(keys+[amount]))==len(keys)+1 and all(c0<=x<=c1 for x in keys+[amount]),"MAPPING","keys/amount must be distinct inside range")
        cells,ignored,other=load_workbook(data,L,sheet,sel,args.numeric_amount_policy)
        vals=[];maps=[];numbers=[];tc=collections.Counter();invalid_keys=[];invalid_amounts=[];line=1
        for r in range(r0,r1+1):
            row=[];ty=[]
            for c in range(c0,c1+1):
                v,t,fmt=cells.get((r,c),("","absent_blank",0))
                if r==r0:need(t in STORED_TEXT and v.strip(WS),"HEADER","header must be nonempty text")
                elif t in NUM:
                    coord=colstr(c)+str(r)
                    try:
                        need(c==amount,"TYPE","non-amount numeric cell")
                        need(args.numeric_amount_policy=="stored_plain_decimal" and args.ack_stored_numeric_lexeme,"NUMBER_POLICY","stored numeric amount requires explicit approval")
                        need(NUMAMT.fullmatch(v) is not None and sum(ch.isascii() and ch.isdigit() for ch in v)<=15 and fmt in (0,1,2) and not(fmt==1 and "." in v),"NUMBER_POLICY","unsupported stored decimal lexeme or format")
                        numbers.append({"xlsx_cell":coord,"record_number":r-r0,"csv_column":c-c0+1,"storage_type":t,"stored_lexeme":v,"effective_numfmt_id":fmt,"csv_value":v})
                    except Refuse as e:e.coordinate=coord;raise
                row.append(v);ty.append(t);tc[t]+=1
            if r==r0:need(len(set(row))==len(row),"HEADER","duplicate exact headers")
            elif any(not row[k-c0].strip(WS) for k in keys):invalid_keys.append(r-r0)
            if r>r0 and not AMT.fullmatch(row[amount-c0]):invalid_amounts.append(r-r0)
            maps.append({"record_number":r-r0,"xlsx_row":r,"csv_start_line":line,"cell_types":ty})
            vals.append(row);line+=1+sum(v.count("\n") for v in row)
        stream=io.StringIO(newline="");csv.writer(stream,quoting=csv.QUOTE_ALL,lineterminator="\r\n").writerows(vals)
        out=stream.getvalue().encode("utf-8-sig");need(len(out)<=L["max_csv_bytes"],"RESOURCE","actual CSV bytes cap")
        csv.field_size_limit(32767*4)
        need(list(csv.reader(io.StringIO(out.decode("utf-8-sig"),newline=""),strict=True))==vals,"OUTPUT","CSV self verification failed")
        cm=[{"csv_column":c-c0+1,"xlsx_column":colstr(c),"header":vals[0][c-c0],"role":("key"+str(keys.index(c)+1) if c in keys else "amount" if c==amount else "other")} for c in range(c0,c1+1)]
        meta={"source_name":path.name,"source_bytes":len(data),"source_sha256":sha(data),"source_sha256_after":sha(data),"sheet":sheet,"range":getattr(args,side+"_range"),"header_row":r0,"first_data_row":r0+1,"last_data_row":r1,"ignored_visible_sheet_count":other,"ignored_outside_blank_cells":ignored,"csv_file":side+".csv","csv_bytes":len(out),"csv_sha256":sha(out),"utf8_bom":True,"data_records":nrow,"columns":ncol,"cells_including_header":ncells,"header":vals[0],"column_map":cm,"keys_in_order":[k-c0+1 for k in keys],"amount_column":amount-c0+1,"row_map":maps,"type_counts":dict(sorted(tc.items())),"numeric_amounts":numbers,"numeric_amount_count":len(numbers),"blank_empty_count":sum(tc.get(k,0) for k in BLANKS),"invalid_key_records":invalid_keys,"invalid_key_record_count":len(invalid_keys),"invalid_amount_records":invalid_amounts,"invalid_amount_record_count":len(invalid_amounts)}
        return out,meta
    except Refuse as e:e.side=side;raise

def limits(args):return {k:getattr(args,k) for k in DEFAULTS}
def write_new(p,b):
    with p.open("xb") as f:
        f.write(b);f.flush();os.fsync(f.fileno())
    need(p.read_bytes()==b,"OUTPUT","artifact readback mismatch")
def inputs(args,L):
    out=[]
    for side in ("left","right"):
        try:out.append(snapshot(getattr(args,side),L["max_file_bytes"]))
        except Refuse as e:e.side=side;raise
    need(out[0][2]!=out[1][2],"FILE","same source file or hard-link alias")
    need(sum(len(x[1]) for x in out)<=L["max_total_input_bytes"],"RESOURCE","aggregate input cap")
    return out
def check_sources(args,L,man):
    A=inputs(args,L)
    for side,s in zip(("left","right"),A):
        need(sha(s[1])==man[side]["source_sha256"] and len(s[1])==man[side]["source_bytes"],"SOURCE_CHANGED","source bytes changed before publication")
    return A
def worker(args,stage):
    try:
        if sys.platform.startswith("linux"):
            import resource
            resource.setrlimit(resource.RLIMIT_AS,(768*MIB,768*MIB))
            cap=limits(args)["timeout_seconds"]+1
            resource.setrlimit(resource.RLIMIT_CPU,(cap,cap+1))
        L=limits(args);A=inputs(args,L)
        result={};m={"schema":"xlsx-literal-bridge/v1","version":VERSION,"tool_version":VERSION,"status":"complete","currency":args.currency,"basis":args.basis,"numeric_amount_policy":args.numeric_amount_policy,"confirmations":{"authorized_deidentified":True,"same_basis_major_unit":True,"stored_numeric_lexeme":bool(args.ack_stored_numeric_lexeme)},"limits":{"defaults":DEFAULTS,"actual":L},"storage_value_not_display":True}
        for s,snap in zip(("left","right"),A):
            b,meta=build_side(args,s,L,snap);result[s+".csv"]=b;m[s]=meta
        A2=check_sources(args,L,m)
        for a,b in zip(A,A2):
            need(a[3]==b[3],"SOURCE_CHANGED","source identity changed during conversion")
        result["manifest.json"]=(json.dumps(m,ensure_ascii=False,separators=(",",":"),sort_keys=True)+"\n").encode("utf8")
        result["COMPLETE.txt"]=MARKER
        need(sum(map(len,result.values()))<=L["max_output_bytes"],"RESOURCE","aggregate output byte cap")
        p=pathlib.Path(stage)
        for n,b in result.items():write_new(p/n,b)
    except Refuse as e:print(str(e),file=sys.stderr);sys.exit(2)
    except MemoryError:print("RESOURCE memory limit",file=sys.stderr);sys.exit(2)
    except KeyboardInterrupt:print("CANCEL interrupted",file=sys.stderr);sys.exit(130)
    except Exception:print("STRUCTURE or OUTPUT processing refused (unsupported or malformed input)",file=sys.stderr);sys.exit(2)
def publish(stage,dest):
    if sys.platform.startswith("linux"):
        import ctypes,errno
        libc=ctypes.CDLL(None,use_errno=True);fn=getattr(libc,"renameat2",None)
        need(fn is not None,"OUTPUT","filesystem has no supported no-overwrite publication primitive")
        fn.argtypes=[ctypes.c_int,ctypes.c_char_p,ctypes.c_int,ctypes.c_char_p,ctypes.c_uint]
        fn.restype=ctypes.c_int
        rc=fn(-100,os.fsencode(stage),-100,os.fsencode(dest),1)
        need(rc==0,"OUTPUT","exclusive directory publication refused")
    elif os.name=="nt":
        try:os.rename(stage,dest)
        except OSError:raise Refuse("OUTPUT","exclusive directory publication refused")
    else:
        raise Refuse("OUTPUT","unsupported platform no-overwrite publication")
class SafeParser(argparse.ArgumentParser):
    def error(self,message):
        self.exit(2,"MAPPING invalid or missing command arguments; use --help for syntax\n")
def parse_args(argv=None):
    p=SafeParser(description="Local narrow XLSX to two literal UTF-8 CSV files; no spreadsheet execution.")
    for side in ("left","right"):
        p.add_argument("--"+side,required=True)
        for n in ("sheet","range","amount"):p.add_argument("--"+side+"-"+n,required=True)
        p.add_argument("--"+side+"-key",action="append",required=True)
    p.add_argument("--currency",required=True);p.add_argument("--basis",required=True)
    p.add_argument("--ack-authorized-deidentified",action="store_true")
    p.add_argument("--ack-same-basis-major-unit",action="store_true")
    p.add_argument("--numeric-amount-policy",choices=("text_only","stored_plain_decimal"),default="text_only")
    p.add_argument("--ack-stored-numeric-lexeme",action="store_true")
    p.add_argument("--output",required=True)
    for k,v in DEFAULTS.items():p.add_argument("--"+k.replace("_","-"),type=int,default=v)
    return p.parse_args(argv)
def validate_args(a):
    need(a.ack_authorized_deidentified and a.ack_same_basis_major_unit,"MAPPING","explicit authorization and same-basis acknowledgments required")
    need(re.fullmatch("[A-Z]{3}",a.currency) is not None and 1<=len(a.basis)<=200 and a.basis.strip(WS),"MAPPING","currency/basis required")
    check_text(a.basis,200)
    need(len(a.left_key)==len(a.right_key) and len(a.left_key) in (1,2),"MAPPING","same one/two key count required")
    need(a.numeric_amount_policy!="stored_plain_decimal" or a.ack_stored_numeric_lexeme,"NUMBER_POLICY","separate numeric acknowledgment required")
    for k,v in DEFAULTS.items():need(1<=getattr(a,k)<=v,"RESOURCE","limit must be positive and no larger than default")
def main(argv=None):
    stage=None;proc=None;committed=False;begin=time.monotonic()
    try:
        args=parse_args(argv);validate_args(args);L=limits(args)
        dest=abs_path(args.output,"OUTPUT",False)
        def source_identity(path):
            s=abs_path(path,"FILE").lstat();need(stat.S_ISREG(s.st_mode),"FILE","not regular source")
            return (s.st_dev,s.st_ino,s.st_size,s.st_mtime_ns,s.st_ctime_ns)
        original_ids=[source_identity(getattr(args,k)) for k in ("left","right")]
        stage=pathlib.Path(tempfile.mkdtemp(prefix=".xlsx-bridge-private-",dir=dest.parent))
        proc=mp.get_context("spawn").Process(target=worker,args=(args,str(stage)))
        proc.start();proc.join(max(0,L["timeout_seconds"]-(time.monotonic()-begin)))
        if proc.is_alive():
            proc.kill();proc.join();raise Refuse("TIMEOUT","wall-time limit reached")
        if proc.exitcode==130:raise Refuse("CANCEL","worker interrupted")
        if proc.exitcode!=0:
            if proc.exitcode==2:return 2
            raise Refuse("RESOURCE","isolated worker exited without completion")
        need({p.name for p in stage.iterdir()}=={"left.csv","right.csv","manifest.json","COMPLETE.txt"},"OUTPUT","staged output incomplete")
        want=stage/"manifest.json";m=json.loads(want.read_text(encoding="utf8"))
        need(m["schema"]=="xlsx-literal-bridge/v1" and m["status"]=="complete" and (stage/"COMPLETE.txt").read_bytes()==MARKER,"OUTPUT","invalid completion markers")
        for s in ("left","right"):
            b=(stage/(s+".csv")).read_bytes();need(len(b)==m[s]["csv_bytes"] and sha(b)==m[s]["csv_sha256"],"OUTPUT","CSV failed final readback")
        final_snaps=check_sources(args,L,m)
        need([x[3] for x in final_snaps]==original_ids,"SOURCE_CHANGED","source identity changed during batch")
        need(time.monotonic()-begin<=L["timeout_seconds"],"TIMEOUT","wall-time limit reached")
        abs_path(str(dest),"OUTPUT",False)
        # Keep the single commit point non-interruptible by Ctrl-C. No partial published output.
        h=signal.signal(signal.SIGINT,signal.SIG_IGN)
        try:publish(stage,dest);committed=True
        finally:signal.signal(signal.SIGINT,h)
        print("PASS xlsx-literal-bridge/v1 complete");return 0
    except KeyboardInterrupt:
        print("CANCEL interrupted",file=sys.stderr);return 0 if committed else 130
    except Refuse as e:print(str(e),file=sys.stderr);return 124 if e.code=="TIMEOUT" else 130 if e.code=="CANCEL" else 2
    except (OSError,ValueError,TypeError,KeyError,RuntimeError):print("OUTPUT unable to create or verify private staging",file=sys.stderr);return 2
    finally:
        if proc is not None and proc.is_alive():proc.kill();proc.join()
        if stage is not None and not committed:shutil.rmtree(stage,ignore_errors=True)
if __name__=="__main__":
    mp.freeze_support();sys.exit(main())
