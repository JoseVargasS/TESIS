import openpyxl, json, statistics, glob, os
from pathlib import Path
p=Path(glob.glob('*.xlsm')[0])
w=openpyxl.load_workbook(p, data_only=True, read_only=True, keep_vba=True)
report=[]
for sn in ['CCR70','CCR85','CCR95','ASCR85 01','ASCR85 02','ASCR85 03.1D','ASCR85 03.2D','ASCR85 03.3D','8515 1raD','8515 2daD','8515 3raD','Piloto 7030','Piloto 6040','CuadroPiloto']:
 s=w[sn]; report.append(f'\n### {sn} rows={s.max_row} cols={s.max_column}')
 for ri,row in enumerate(s.iter_rows(values_only=True),1):
  vals=[(i+1,v) for i,v in enumerate(row) if v is not None]
  if vals and (ri<28 or any(str(v).lower() in ('prom','promedio','resultados de análisis','resultados físicos y químicos') for _,v in vals) or (sn.startswith('Piloto') and (any(any(k in str(v).lower() for k in ['%psalt','%sal','CEAGUA','Boro','sulfato','cloruro','dureza','fase de ensayos','temperatura de mezcla','phconcentrado']) for _,v in vals)))):
   report.append(f'R{ri}: {vals}')
# formulas and their cached values in selected sheets
wf=openpyxl.load_workbook(p,data_only=False,read_only=True,keep_vba=True)
report.append('\n### FORMULAS key pilot sheets')
for sn in ['Piloto 7030','Piloto 6040','CuadroPiloto','CCR70','CCR85','CCR95']:
 s=wf[sn]; sf=w[sn]
 found=0
 for row in s.iter_rows():
  for c in row:
   if c.data_type=='f':
    v=sf[c.coordinate].value
    report.append(f'{sn}!{c.coordinate} formula={c.value} cached={v}')
    found+=1
    if found>=15: break
  if found>=15: break
Path('data_review.txt').write_text('\n'.join(report),encoding='utf-8')
print('Created data_review.txt; sheets=',len(w.sheetnames),'size=',Path('data_review.txt').stat().st_size)
print('Sheet dimensions:',{sn:(w[sn].max_row,w[sn].max_column) for sn in ['CCR70','CCR85','CCR95','ASCR85 01','ASCR85 02','ASCR85 03.1D','ASCR85 03.2D','ASCR85 03.3D','8515 1raD','8515 2daD','8515 3raD','Piloto 7030','Piloto 6040','CuadroPiloto']})
