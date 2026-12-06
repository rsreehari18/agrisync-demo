"""Compatibility adapter for ordinary local Python installations (openpyxl)."""
import io,json,re
from openpyxl import Workbook as XLWorkbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import range_boundaries,get_column_letter
class Blob:
    @staticmethod
    def load(path): return open(path,'rb').read()
class Format:
    def __init__(self,r): self.r=r
    def __setattr__(self,k,v):
        if k=='column_width':
            for c in range(self.r.c1,self.r.c2+1): self.r.s.column_dimensions[get_column_letter(c)].width=v
        else: object.__setattr__(self,k,v)
class Range:
    def __init__(self,s,r1,c1,r2,c2): self.s,self.r1,self.c1,self.r2,self.c2=s,r1,c1,r2,c2
    @property
    def values(self): return [[self.s.cell(r,c).value for c in range(self.c1,self.c2+1)] for r in range(self.r1,self.r2+1)]
    @values.setter
    def values(self,rows):
        for r,row in enumerate(rows,self.r1):
            for c,v in enumerate(row,self.c1):
                cell=self.s.cell(r,c); cell.value=v
                if isinstance(v,str) and v.startswith('='): cell.data_type='s'
    @property
    def format(self): return Format(self)
    @format.setter
    def format(self,v):
        for r in range(self.r1,self.r2+1):
            if 'row_height' in v: self.s.row_dimensions[r].height=v['row_height']
            for c in range(self.c1,self.c2+1):
                cell=self.s.cell(r,c)
                if 'fill' in v: cell.fill=PatternFill('solid',fgColor=v['fill'].lstrip('#'))
                if 'font' in v: cell.font=Font(bold=v['font'].get('bold',False),color=v['font'].get('color','#000000').lstrip('#'))
class Sheet:
    def __init__(self,s): self.s=s; self.freeze_panes=self
    def freeze_rows(self,n): self.s.freeze_panes=f'A{n+1}'
    def get_range(self,a):
        c1,r1,c2,r2=range_boundaries(a); return Range(self.s,r1 or 1,c1,r2 or self.s.max_row,c2)
    def get_range_by_indexes(self,r,c,n,m): return Range(self.s,r+1,c+1,r+n,c+m)
    def get_cell(self,r,c): return self.get_range_by_indexes(r,c,1,1)
class Workbook:
    def __init__(self,w): self.w=w; self.worksheets=self
    @staticmethod
    def create():
        w=XLWorkbook(); w.remove(w.active); return Workbook(w)
    def add(self,n): return Sheet(self.w.create_sheet(n))
    def get_item(self,n): return Sheet(self.w[n])
    def inspect(self,options):
        class Result: pass
        result=Result(); result.ndjson='\n'.join(json.dumps({'name':s.title,'address':s.calculate_dimension()}) for s in self.w); return result
class SpreadsheetFile:
    @staticmethod
    def import_xlsx(blob): return Workbook(load_workbook(io.BytesIO(blob)))
    @staticmethod
    def export_xlsx(w): return w.w
