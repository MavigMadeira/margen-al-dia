import json,base64
t=open('template.html').read()
d=json.dumps(json.load(open('data.json')),ensure_ascii=False).replace('<','\\u003c')
b=base64.b64encode(open('Margenes_y_prevision_Taberna_Mar_i_Muntanya.xlsx','rb').read()).decode()
open('index.html','w').write(t.replace('__DATA__',d).replace('__XLSX__',b))
