import openpyxl
from pathlib import Path
w=openpyxl.load_workbook('ETANOL-CC-ASCM.xlsm',data_only=True,read_only=True,keep_vba=True)
out=[]
for sn in ['EnsayoNaOH','8515 L.Cal','7030 L.Cal','5050 L.Cal','CuadroL.Cal']:
 s=w[sn];out.append(f'### {sn}')
 for i,row in enumerate(s.iter_rows(values_only=True),1):
  vals=[(j+1,v) for j,v in enumerate(row) if v is not None]
  if not vals: continue
  txt=' '.join(str(v).upper() for _,v in vals)
  if 'PROM' in txt or 'PH:' in txt or 'RESULTADOS' in txt or 'TDS (PPM)' in txt or 'BORO' in txt or (sn=='EnsayoNaOH' and i>=35) or (sn=='CuadroL.Cal' and 10<=i<=31): out.append(f'{i} {vals}')
Path('lab_additional_review.txt').write_text('\n'.join(out),encoding='utf-8')
print('saved rows',len(out))
