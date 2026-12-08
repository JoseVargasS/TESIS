import openpyxl
from pathlib import Path
w=openpyxl.load_workbook('ETANOL-CC-ASCM.xlsm',data_only=True,read_only=True,keep_vba=True)
names=['CCR70','CCR85','CCR95','CuadrosDSimple','CuadrosCC','Redestilación','EnsayoNaOH','8515 1raD','8515 2daD','8515 3raD','8515 L.Cal','7030 L.Cal','5050 L.Cal','CuadroL.Cal','ASCR85 01','ASCR85 02','ASCR85 03.1D','ASCR85 03.2D','ASCR85 03.3D']
out=[]
for n in names:
    s=w[n]; out.append(f'\n### {n}')
    for i,row in enumerate(s.iter_rows(values_only=True),1):
        vals=[(j+1,x) for j,x in enumerate(row) if x is not None]
        if vals and (i<30 or any(any(k in str(x).upper() for k in ['PROM','RATIO:','T:','CE','TDS','AGUA PRODUCTO','RESULTADO','OBSERVACION']) for _,x in vals)):
            out.append(f'{i} {vals}')
Path('lab_sections.txt').write_text('\n'.join(out),encoding='utf-8')
print('Extracted lab-tab text',len(out))
