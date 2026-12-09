#!/usr/bin/env python3
"""List source workbooks/sheets and conservative field-mapping suggestions."""
import argparse,json,sys
from pathlib import Path
from report_pipeline import read_source,safe_header_map,FIELDS

def main():
    p=argparse.ArgumentParser(description=__doc__); p.add_argument('source'); a=p.parse_args()
    path=Path(a.source)
    try:
        if path.suffix.lower()=='.csv':
            headers,rows,digest,info=read_source(path)
            sheets=[{'name':'(CSV 单表)','headers':headers,'data_rows':len(rows)}]
        else:
            from openpyxl import load_workbook
            wb=load_workbook(path,read_only=True,data_only=False,keep_links=False,keep_vba=False)
            try:
                sheets=[]
                for ws in wb.worksheets:
                    first=next(ws.iter_rows(min_row=1,max_row=1,values_only=True),())
                    count=sum(1 for row in ws.iter_rows(min_row=2,values_only=True) if any(v is not None for v in row))
                    sheets.append({'name':ws.title,'headers':[str(x) if x is not None else '' for x in first],'data_rows':count})
            finally: wb.close()
        out=[]
        for sheet in sheets:
            mappings={}
            for role in FIELDS:
                mapped,ambiguous=safe_header_map(sheet['headers'],role)
                mappings[role]={'matched':{k:sheet['headers'][v] for k,v in mapped.items()},'ambiguous':ambiguous,'required_missing':[f for f in FIELDS[role] if f not in mapped and not(role=='bills' and f=='basis') and not(role=='adjustments' and f=='adjustment_id')]}
            out.append({**sheet,'mappings':mappings})
        print(json.dumps({'source':str(path),'sheets':out,'notice':'只读取表头和行数，不执行公式、宏或外链。需要分析时须明确指定表角色及多工作簿工作表。'},ensure_ascii=False,indent=2))
        return 0
    except Exception as e:
        print(json.dumps({'status':'无法盘点','error':str(e)},ensure_ascii=False),file=sys.stderr); return 2
if __name__=='__main__': raise SystemExit(main())
