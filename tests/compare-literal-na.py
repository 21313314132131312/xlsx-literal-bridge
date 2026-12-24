"""Compare literal NA/NULL on copies of pinned fictional examples only. Linux; pandas/openpyxl already installed for reader comparison."""
import csv, hashlib, importlib.util, json, pathlib, shutil, tempfile, zipfile
import xml.etree.ElementTree as ET
P=pathlib.Path
repo=P(__file__).resolve().parents[1]
spec=importlib.util.spec_from_file_location('demo',repo/'tests/demo.py');demo=importlib.util.module_from_spec(spec);spec.loader.exec_module(demo)
demo.check_pins()
original_samples=demo.SAMPLES
original_pins=demo.PINS.copy()
N='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
XML='xl/worksheets/sheet1.xml'
def mutate_workbook(src,dst,changes,error=False):
 with zipfile.ZipFile(src) as s,zipfile.ZipFile(dst,'w',compression=zipfile.ZIP_DEFLATED) as t:
  for name in s.namelist():
   data=s.read(name)
   if name==XML:
    r=ET.fromstring(data)
    for coord,val in changes.items():
     c=r.find(f'.//{N}c[@r="{coord}"]');assert c is not None
     if error:
      c.set('t','e')
      for child in list(c):c.remove(child)
      ET.SubElement(c,N+'v').text=val
     else:
      x=c.find(f'{N}is/{N}t');assert x is not None;x.text=val
    data=ET.tostring(r,encoding='utf-8')
   t.writestr(name,data)
with tempfile.TemporaryDirectory(prefix='literal-na-') as raw:
 root=P(raw);samples=root/'samples';samples.mkdir()
 mutate_workbook(repo/'samples/left-text.xlsx',samples/'left-text.xlsx',{'E4':'NA','E6':'NULL'})
 for name in ('right-text.xlsx','audit-plan.json'):shutil.copy2(repo/'samples'/name,samples/name)
 demo.SAMPLES=samples;demo.PINS={p.name:demo.digest(p) for p in samples.iterdir()}
 demo.check_pins();plan=json.loads((samples/'audit-plan.json').read_text());good=root/'good'
 demo.convert(plan,good)
 with (good/'left.csv').open(newline='',encoding='utf-8') as f:rows=list(csv.reader(f))
 assert rows[1][3]=='NA' and rows[2][3]=='' and rows[3][3]=='NULL',[(r[3]) for r in rows[:4]]
 import pandas as pd
 import warnings
 with warnings.catch_warnings():
  warnings.simplefilter('ignore')
  default=pd.read_excel(samples/'left-text.xlsx',header=None,dtype=object)
  strict=pd.read_excel(samples/'left-text.xlsx',header=None,dtype=object,keep_default_na=False)
 assert pd.isna(default.iloc[3,4]) and pd.isna(default.iloc[4,4]) and pd.isna(default.iloc[5,4])
 assert strict.iloc[3,4]=='NA' and strict.iloc[4,4]=='' and strict.iloc[5,4]=='NULL'
 print('three stored literal/empty-text classifications: pandas dtype=object, keep_default_na=False 3/3; dtype=object with default NA recognition all missing; literal bridge 3/3')
 demo.audit(good,0,{'status':'PASS','matched':4,'different':0,'missing':0,'extra':0})
 for token in (b'"NA"',b'"NULL"'):
  bad=root/('bad'+str(len(token)));shutil.copytree(good,bad)
  f=bad/'left.csv';data=f.read_bytes();assert data.count(token)==1;f.write_bytes(data.replace(token,b'""'))
  m=bad/'manifest.json';body=json.loads(m.read_text());body['left']['csv_sha256']=demo.digest(f);body['left']['csv_bytes']=f.stat().st_size
  m.write_text(json.dumps(body,ensure_ascii=False,sort_keys=True),encoding='utf-8')
  demo.audit(bad,1,{'status':'DIFFERENT','matched':2,'different':2,'missing':0,'extra':0})
 print('source-plan replay: original PASS, both changed+refreshed candidates DIFFERENT; 3/3')
 demo.check_pins()
 # A true Excel error is a distinct unsupported input, not treated as text or silently lost.
 mutate_workbook(repo/'samples/left-text.xlsx',samples/'left-text.xlsx',{'E4':'#DIV/0!'},error=True)
 demo.PINS['left-text.xlsx']=demo.digest(samples/'left-text.xlsx')
 error_out=root/'error-output'
 args=[repo/'xlsx_bridge.py']
 for side in ('left','right'):
  b=plan[side];args += ['--'+side,samples/(side+'-text.xlsx'),'--'+side+'-sheet',b['sheet'],'--'+side+'-range',b['range'],'--'+side+'-amount',b['amount']]
  for key in b['keys']:args+=['--'+side+'-key',key]
 args+=['--currency',plan['currency'],'--basis',plan['basis'],'--ack-authorized-deidentified','--ack-same-basis-major-unit','--output',error_out]
 refused=demo.run(args);assert refused.returncode==2 and 'TYPE' in refused.stderr and 'unsupported cell type' in refused.stderr
 assert not (error_out/'COMPLETE.txt').exists()
 print('typed Excel error (synthetic): TYPE refusal exit 2, no completion marker')
 demo.SAMPLES=original_samples;demo.PINS=original_pins;demo.check_pins()
