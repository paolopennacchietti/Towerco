import json
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L
S=json.load(open('spec.json'))
for c in S['sites'] +S['cands']+S['equip']: pass
wb=Workbook()
hf=PatternFill('solid',fgColor='1F3A5F');rf=PatternFill('solid',fgColor='B3261E');nf=PatternFill('solid',fgColor='EEF2F7');ex=PatternFill('solid',fgColor='FFF4CC')
ins=wb.active;ins.title='Instructions'
lines=['Site Milestone Register - bulk import template','',
'1. Fill the Sites sheet: one row per site. Only Site ID, Site name, Site category and Structure type are mandatory (red headers).',
'2. Candidates sheet: up to 3 candidate locations per site, repeat the Site ID on each row.',
'3. Equipment sheet: one row per equipment item, repeat the Site ID. Listing a site here REPLACES its whole equipment list in the register.',
'4. Do not rename the header row or the sheets. Columns may be left empty; you may delete unused columns.',
'5. Rows whose Site ID starts with EXAMPLE are ignored (yellow rows). Delete or overwrite them.',
'6. Import: in the register press Import (next to Export), choose this file, check the preview, confirm.',
'',
'Update rules (database behaviour):',
'- Site ID not yet in the register: a new site is created, with defaults for blank fields (OpCo Ooredoo, landlord Private, route SR, acceptance A1).',
'- Site ID already in the register: only the NON-BLANK cells overwrite the stored values; blank cells leave the current value untouched.',
'- Candidates are matched by name per site (max 3). Equipment sheet replaces the equipment of the listed sites.',
'- Milestone dates are not imported; they are kept as they are.',
'',
'Checks applied: coordinates inside Qatar, Government landlord not allowed for rooftop structures, route RO only for BTS, zone must belong to the region,',
'dates as YYYY-MM-DD (Excel dates also accepted), equipment model from the approved list or custom dimensions given.',
'Invalid rows are skipped and listed in an error report.','',
'Drop-downs show the standard values; other text is allowed with a warning. The Lists sheet holds the values.']
for i,t in enumerate(lines,1):
    ins.cell(i,1,t)
ins['A1'].font=Font(bold=True,size=14);ins.column_dimensions['A'].width=140
lst=wb.create_sheet('Lists')
N=2500
def sheet(name,cols,ex_rows):
    ws=wb.create_sheet(name)
    for c,(k,hd,t,req,opt,note,*_al) in enumerate(cols,1):
        cell=ws.cell(1,c,hd);cell.font=Font(bold=True,color='FFFFFF');cell.fill=rf if req else hf
        cell.alignment=Alignment(wrap_text=True,vertical='center')
        n=ws.cell(2,c,note);n.font=Font(italic=True,size=8,color='555555');n.fill=nf;n.alignment=Alignment(wrap_text=True,vertical='top')
        ws.column_dimensions[L(c)].width=max(14,min(30,len(hd)+4))
        for r,row in enumerate(ex_rows):
            v=row.get(k)
            if v is not None:
                x=ws.cell(3+r,c,v);x.fill=ex
        if t=='date':
            for r in range(3,N+3): ws.cell(r,c).number_format='yyyy-mm-dd'
        if opt:
            col=L(len(lst_cols)+1); 
            lst_cols.append(1)
            lst.cell(1,len(lst_cols),name+': '+hd).font=Font(bold=True)
            for i,o in enumerate(opt,2): lst.cell(i,len(lst_cols),o)
            dv=DataValidation(type='list',formula1="=Lists!$%s$2:$%s$%d"%(L(len(lst_cols)),L(len(lst_cols)),len(opt)+1),allow_blank=True,errorStyle='warning',showErrorMessage=True,errorTitle='Not in list',error='Value not in the standard list. Keep it anyway?')
            ws.add_data_validation(dv);dv.add('%s3:%s%d'%(L(c),L(c),N+2))
    ws.row_dimensions[1].height=42;ws.row_dimensions[2].height=48
    ws.freeze_panes='C3'
    return ws
lst_cols=[]
E1=dict(sid='EXAMPLE-001',name='Example Al Khor rooftop',tenant='Ooredoo',rgn='Region 1',zone='Al Khor',category='BTS',stype='RTP - Rooftop Pole',height=6,bldg=18,loading='Medium',landlord='Private',route='SR',acc='A1',start='2026-01-15',tcd='2026-06-30',lat=25.68,lng=51.5,p_grid='On-grid',p_conn='Directly with Kahramaa',p_kcon='KM-123456',p_kdate='2025-11-01',p_kpow=100,p_kunit='kVA',p_genset='Yes',p_own='Owned',p_gmfr='Cummins',p_kva=60,p_r1mfr='Eltek',p_r1model='Flatpack2',p_r1rate=48,p_r1unit='kW',p_r1n=3,p_rms='Yes',p_rmsmfr='Huawei',b_cat='BTS',**{'tt_Vodafone Qatar':'Cash','tf_Vodafone Qatar':4000})
sheet('Sites',S['sites'],[E1])
sheet('Candidates',S['cands'],[dict(sid='EXAMPLE-001',name='Cand A',loc='Plot 12',lat=25.68,lng=51.5,landlord='Private',stype='RTP - Rooftop Pole',ht=6,ld='Medium',status='Identified',sel='No')])
sheet('Equipment',S['equip'],[dict(sid='EXAMPLE-001',owner='Ooredoo Qatar',type='MW dish',dia='0.6',qty=1,ht=22,az=90),dict(sid='EXAMPLE-001',owner='Vodafone Qatar',type='Antenna / AAU',model='',qty=3,ht=24,az=120)])
wb.move_sheet('Lists',offset=3)
wb.save('/mnt/user-data/outputs/Site_Register_Import_Template.xlsx')
print('ok')
