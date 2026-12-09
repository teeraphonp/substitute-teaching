import json
s=open('tools/src.html').read()
d=json.dumps(json.load(open('tools/teachers.json')),ensure_ascii=False,separators=(',',':')).replace('<','\\u003c')
g=__import__('base64').b64encode(open('tools/garuda.png','rb').read()).decode()
open('index.html','w').write(s.replace('__DATA__',d).replace('__GARUDA__',g))
