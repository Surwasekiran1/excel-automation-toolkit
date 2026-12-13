import argparse
from openpyxl import load_workbook, Workbook

def clean(source, destination):
    src=load_workbook(source,read_only=True,data_only=True)
    try:
        out=Workbook()
        out.remove(out.active)
        for sheet in src.worksheets:
            target=out.create_sheet(sheet.title)
            seen=set()
            for row in sheet.values:
                row=tuple(v.strip() if isinstance(v,str) else v for v in row)
                if all(v is None or v=="" for v in row) or row in seen: continue
                seen.add(row)
                target.append(row)
                for cell in target[target.max_row]:
                    if isinstance(cell.value,str): cell.data_type="s"
        out.save(destination)
    finally:
        src.close()

if __name__=="__main__":
    p=argparse.ArgumentParser(description="Clean Excel worksheets")
    p.add_argument("source"); p.add_argument("destination")
    a=p.parse_args()
    clean(a.source,a.destination)
