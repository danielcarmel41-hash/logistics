"""Turns the standalone HTML report into the hosted-artifact variant (data in data.json, copy-to-clipboard instead of download)."""
import re,sys
out=sys.argv[1]
t=open('scripts/html_template.html',encoding='utf8').read()
html=open('output/Quarter_End_Truck_Planning.html',encoding='utf8').read()
data=re.search(r'const D=(\{.*?\});\nconst S=D\.stops',html,re.S).group(1)
open(out+'/data.json','w',encoding='utf8').write(data)
page=re.sub(r'<!doctype html>\s*<html[^>]*><head>','',t).replace('</head><body>','').replace('</body></html>','')
page=page.replace('<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">','<meta name="claude:viewport-fit-sides" content="cover">').replace('<title>Quarter-end truck planning</title>','<title>Truck booking plan</title>')
page=page.replace('const D=/*DATA*/null;\nconst S=D.stops,L=D.lines;',"fetch('data.json').then(r=>r.json()).then(D=>{\nconst S=D.stops,L=D.lines;")
page=page.replace('render();\n</script>','render();\n}).catch(e=>{document.getElementById("view").innerHTML="<p class=note>Could not load the data file.</p>"});\n</script>')
page,n=re.subn(r"const a=document\.createElement\('a'\);a\.href=URL\.createObjectURL.*?a\.click\(\)\}",lambda m:"const b=document.getElementById('exp');const done=()=>{if(b){const o=b.textContent;b.textContent='Copied - paste into Excel';setTimeout(()=>{b.textContent=o},2500)}};const fb=()=>{const ta=document.createElement('textarea');ta.value=t;document.body.appendChild(ta);ta.select();try{document.execCommand('copy');done()}catch(e){}ta.remove()};try{navigator.clipboard.writeText(t).then(done,fb)}catch(e){fb()}}",page,flags=re.S)
page=page.replace('Export CSV','Copy table (paste into Excel)')
assert n==1 and 'a.download' not in page and 'fetch(' in page
open(out+'/page.html','w',encoding='utf8').write(page); print('ok')
