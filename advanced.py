from io import BytesIO
from openpyxl import Workbook,load_workbook

def merge_clean(inputs):
    out=Workbook()
    sheet=out.active
    sheet.title="Combined"
    header=None
    seen=set()
    removed=0
    for data in inputs:
        book=load_workbook(BytesIO(data),read_only=True,data_only=True)
        try:
            rows=iter(book.active.values)
            first=next(rows,None)
            if first is None: continue
            if header is None:
                header=first
                sheet.append(header)
            elif first!=header: raise ValueError("Headers must match")
            for row in rows:
                row=tuple(v.strip() if isinstance(v,str) else v for v in row)
                if row in seen or all(v is None or v=="" for v in row):
                    removed+=1
                    continue
                seen.add(row)
                sheet.append(row)
        finally: book.close()
    for row in sheet.iter_rows():
        for cell in row:
            if isinstance(cell.value,str): cell.data_type="s"
    buf=BytesIO()
    out.save(buf)
    return buf.getvalue(),len(seen),removed
