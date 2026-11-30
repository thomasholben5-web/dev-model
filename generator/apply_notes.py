"""apply_notes.py — address the 13 embedded notes (growth kept monthly-continuous per user)."""
import sys
from copy import copy
import openpyxl
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

def cpstyle(dst, src):
    dst.font=copy(src.font); dst.fill=copy(src.fill); dst.border=copy(src.border)
    dst.alignment=copy(src.alignment); dst.number_format=src.number_format

def replace_am_term(formula, repl):
    """Replace the `AssetMgmtFeePct*(<balanced parens>)` term with repl."""
    key='AssetMgmtFeePct*('
    i=formula.find(key)
    if i<0: return formula
    j=i+len(key)-1               # index of the opening '(' of the balanced group
    depth=0; k=j
    while k<len(formula):
        if formula[k]=='(': depth+=1
        elif formula[k]==')':
            depth-=1
            if depth==0: break
        k+=1
    return formula[:i]+repl+formula[k+1:]

def build(wb):
    db=wb['Dashboard']; pf=wb['Proforma']; ip=wb['Inputs']; op=wb['Operating']
    mc=wb['Monthly CF']; wf=wb['Waterfall']; rt=wb['Returns']
    FIRST,LAST=5,376
    def repoint(n,ref):
        if n in wb.defined_names: del wb.defined_names[n]
        wb.defined_names.add(DefinedName(n,attr_text=ref))

    # 1) Dashboard B2: NRSF -> average SF per unit
    db['B2'].value=('=City&", "&State&"   •   "&TotalUnits&" units   •   "'
                    '&TEXT(NRSF/TotalUnits,"#,##0")&" avg SF/unit"')

    # 2) Dashboard: add Entry Cap Rate above Exit Cap Rate (shift r8-11 -> r9-12)
    for r in range(11,7,-1):          # 11,10,9,8  -> move to r+1
        for col in ('B','C'):
            s=db[f'{col}{r}']; d=db[f'{col}{r+1}']
            d.value=s.value; cpstyle(d,s)
    db['B8'].value='Entry Cap Rate'; cpstyle(db['B8'],db['B7'])
    db['C8'].value='=EntryCapRate';  cpstyle(db['C8'],db['C7'])

    # 3) Dashboard F24: debt yield as %, DSCR to 2dp
    db['F24'].value='=TEXT(ConDYtest,"0.00%")&"  /  "&TEXT(ConDSCRtest,"0.00")'
    # 4) Dashboard F26: LTV/debt-yield as %, DSCR to 2dp
    db['F26'].value='=TEXT(PermLTVtest,"0.00%")&"  /  "&TEXT(PermDSCRtest,"0.00")'

    # 5) Proforma C39: Asset Management Fee -> $ / unit / yr input (was % of EGI)
    pf['B39'].value='Asset Management Fee ($/unit/yr)'
    pf['C39'].value=250                      # $/unit/yr input (was 1% of EGI); user sets
    pf['C39'].number_format='$#,##0'
    pf['G39'].value='=AssetMgmtFeePerUnit*TotalUnits'
    repoint('AssetMgmtFeePerUnit',"'Proforma'!$C$39")
    MONTHLY='AssetMgmtFeePerUnit*TotalUnits/12'
    for m in range(1,LAST-FIRST+2):
        c=get_column_letter(FIRST+m-1)
        # Operating row 40 (combined reserves+tax+AM): swap the AM term
        v=op[f'{c}40'].value
        if isinstance(v,str): op[f'{c}40'].value=v.replace(f'AssetMgmtFeePct*{c}$23', MONTHLY)
        # Operating row 71 (static below-NOI): AssetMgmtFeePct*(EGI expr) -> monthly $
        v71=op[f'{c}71'].value
        if isinstance(v71,str) and 'AssetMgmtFeePct' in v71:
            op[f'{c}71'].value=replace_am_term(v71, MONTHLY)
        # Monthly CF rows 33 (AM fee) and 34 (reserves back-out)
        mc[f'{c}33'].value=f'=-{MONTHLY}'
        mc[f'{c}34'].value=f'=-(Operating!{c}$40-{MONTHLY})'
        # Waterfall row 46 (GP AM fee, gated to dispo)
        wf[f'{c}46'].value=f'=IF({c}$20<=DispoMonth,{MONTHLY},0)'

    # 6-9) Inputs KPIs -> gross IRR / MOIC
    ip['B3'].value='Levered IRR (gross)';   ip['B4'].value='=LevIRRgross'
    ip['E3'].value='Levered MOIC (gross)';  ip['E4'].value='=LevMOICgross'
    ip['B6'].value='Unlevered IRR (gross)'; ip['B7'].value='=UnlevIRRgross'
    ip['E6'].value='Unlevered MOIC (gross)';ip['E7'].value='=UnlevMOICgross'

    # 10) Inputs H7 -> Static Value per unit
    ip['H6'].value='Static Value / Unit'
    ip['H7'].value='=StaticValue/TotalUnits'; ip['H7'].number_format='$#,##0'

    # 11) Inputs C37 -> dropdown list of month-start dates (hidden helper col Z)
    for i in range(1,85):
        z=ip[f'Z{i}']; z.value=f'=EDATE(InceptionDate,{i-1})'; z.number_format='mmm-yyyy'
    ip.column_dimensions['Z'].hidden=True
    for dv in list(ip.data_validations.dataValidation):
        if dv.sqref is not None and 'C37' in str(dv.sqref):
            ip.data_validations.dataValidation.remove(dv)
    dv=DataValidation(type='list',formula1='$Z$1:$Z$84',allow_blank=True,showInputMessage=False,showErrorMessage=False)
    ip.add_data_validation(dv); dv.add(ip['C37'])

    # 13) Returns C22: development spread over ENTRY cap rate
    rt['C22'].value='=(YieldOnCost-EntryCapRate)*10000'

    # remove all addressed notes
    removed=0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.comment: c.comment=None; removed+=1
    return {'notes_removed':removed}

def main():
    wb=openpyxl.load_workbook(sys.argv[1]); print('applied:',build(wb)); wb.save(sys.argv[2]); print('saved',sys.argv[2])
if __name__=='__main__': main()
