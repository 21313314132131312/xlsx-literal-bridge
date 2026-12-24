"""Original, local-only, fixed-input microbenchmark. No third-party scripts downloaded."""
from pathlib import Path
from hashlib import sha256
from collections import defaultdict
from datetime import datetime
import json, math, numbers, platform, tempfile, importlib.metadata as md
import openpyxl, pandas as pd

INPUT=None
OUT=None

# Predetermined contract: underlying typed cell values with stable source coordinate,
# not the formatted Excel display. Numbers permit int/float equality; text exact.
# Public Qwen issue supplied the first four values; remaining cases originally chosen.
EXPECTED={
"Identifiers":{
"A2":("text","00123"),"B2":("number",7.5),
"A3":("text","00456"),"B3":("number",12)},
"Edge":{
"A2":("text","NA"),"A3":("text","  "), "A4":("blank",None),
"A5":("text",""), # explicit empty inline string is not necessarily round-trippable
"A6":("text","=1+2"),"A7":("number",123),
"A8":("formula","=1+2"),"A9":("text","9223372036854775808"),
"A10":("text","  SKU  "), "A11":("text","00123"),
"A12":("text","X|Y"),"A13":("text","NULL"),"A14":("number",0),
"A15":("text","0"),"A16":("text","12.00")}}
# A5 excluded from scored contract: OOXML producers and readers may not distinguish
# an explicit empty string from a blank, so report separately.
EXCLUDED={("Edge","A5")}
EXPECTED_FORMAT={("Edge","A7"):"00000"}

def digest(p):
    return sha256(p.read_bytes()).hexdigest()

def initialize():
    if INPUT.exists():
        return
    wb=openpyxl.Workbook()
    id=wb.active
    id.title='Identifiers'
    id.append(['Account ID','Amount'])
    id.append(['00123',7.5]); id.append(['00456',12])
    e=wb.create_sheet('Edge'); e.append(['Value','Anchor'])
    for coord,(kind,val) in EXPECTED['Edge'].items():
        c=e[coord]
        c.value=val
        if kind=='text':
            c.data_type='s'
        if coord=='A7':
            c.number_format='00000'
        e[f'B{c.row}']=f'anchor-{c.row}'
    wb.save(INPUT)

def norm(x):
    if isinstance(x,str): return ('text',x)
    if x is None: return ('blank',None)
    if isinstance(x,bool): return ('boolean',x)
    if isinstance(x,numbers.Real):
        if math.isnan(float(x)): return ('missing_nan',None)
        return ('number',int(x) if float(x).is_integer() else float(x))
    if pd.isna(x): return ('missing_nan',None)
    return (type(x).__name__,str(x))

def pandas_reader(kw):
    def reader():
        sheets=pd.read_excel(INPUT,sheet_name=None,header=0,engine='openpyxl',**kw)
        result={}
        for sheet,cells in EXPECTED.items():
            fr=sheets[sheet]
            for coord in cells:
                r,c=openpyxl.utils.cell.coordinate_to_tuple(coord)
                if r-2>=len(fr.index) or c-1>=len(fr.columns):
                    result[(sheet,coord)]=('not_returned',None)
                else:
                    result[(sheet,coord)]=norm(fr.iat[r-2,c-1])
        return result
    return reader

def openpyxl_reader(data_only=False):
    def reader():
        wb=openpyxl.load_workbook(INPUT, data_only=data_only)
        try:
            result={}
            for sheet,cells in EXPECTED.items():
                ws=wb[sheet]
                for coord in cells:
                    c=ws[coord]
                    result[(sheet,coord)]=('formula',c.value) if c.data_type=='f' else norm(c.value)
            return result
        finally: wb.close()
    return reader

def score(reader):
    found=reader()
    rows=[]
    for sheet,cells in EXPECTED.items():
        for coord,expected in cells.items():
            key=(sheet,coord); actual=found.get(key)
            rows.append(dict(sheet=sheet,cell=coord,expected=expected,actual=actual,
                             pass_exact=None if key in EXCLUDED else actual==expected))
    by_sheet=defaultdict(lambda:{'passed':0,'total':0})
    for row in rows:
        if row['pass_exact'] is not None:
            by_sheet[row['sheet']]['total']+=1
            by_sheet[row['sheet']]['passed']+=int(row['pass_exact'])
    return dict(passed=sum(v['passed'] for v in by_sheet.values()),
                total=sum(v['total'] for v in by_sheet.values()),
                by_sheet=dict(by_sheet),rows=rows)

def main():
    initialize(); before=digest(INPUT)
    checks={
      'pandas_default':pandas_reader({}),
      'pandas_dtype_object_keep_default_na_false':pandas_reader({'dtype':object,'keep_default_na':False}),
      'pandas_dtype_object_na_filter_false':pandas_reader({'dtype':object,'na_filter':False}),
      'openpyxl_formula_mode':openpyxl_reader(False),
      'openpyxl_cached_value_mode':openpyxl_reader(True)}
    results={name:score(reader) for name,reader in checks.items()}
    wb=openpyxl.load_workbook(INPUT,data_only=False)
    formats={f'{s}!{c}':{'expected':f,'actual':wb[s][c].number_format,
                          'pass':f==wb[s][c].number_format} for (s,c),f in EXPECTED_FORMAT.items()}
    wb.close()
    versions={}
    for pkg in ('pandas','openpyxl','tabulate','qwen-agent','markitdown'):
        try: versions[pkg]=md.version(pkg)
        except md.PackageNotFoundError: versions[pkg]=None
    assert digest(INPUT)==before, "Input mutated"
    report={'contract':'same XLSX, exact source-stored typed cell and coordinate; numbers int/float equivalent; unscored empty inline string row A5; no formatted-display guarantee',
            'fixture_sha256':before,'input_unchanged':True,'python':platform.python_version(),
            'versions':versions,'results':results,'openpyxl_number_format_separate':formats,
            'not_run':['Qwen-Agent full parser','Tabulate Markdown rendering','MarkItDown','Anthropic Agent Skill'],
            'caveats':['Only synthetic cell-read comparison, not model benchmark.',
              'Pandas source coordinate inferred under explicit simple fixed table header; not a generic workbook locator.',
              'data_only=True reads formula cached value not calculation; this generated file lacks cached values.',
              'Number format 00000 is metadata separate from base numeric123. No format-rendering comparison.',
              'A5 empty text not scored; not claiming XLSX preserves empty string versus blank.',
              'No formula evaluation, security or business correctness guarantee.']}
    OUT.write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    for name,v in results.items():
        print(name,v['passed'],v['total'],v['by_sheet'])
        for row in v['rows']:
            if row['pass_exact'] is False: print('  FAIL',row['sheet'],row['cell'],row['expected'],row['actual'])
    print('fixture sha256:',before,'unchanged:',digest(INPUT)==before)
    print('separate format:',formats)
    print('versions:',versions)

if __name__=="__main__":
    with tempfile.TemporaryDirectory(prefix="xlsx-reader-comparison-") as td:
        INPUT=Path(td)/"fixture.xlsx"
        OUT=Path(td)/"results.json"
        main()
