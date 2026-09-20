import json, subprocess, re
heads=json.load(open('headings.json')); pages={}
n=int(re.search(r'Pages:\s+(\d+)',subprocess.run(['pdfinfo','Capstone_Report.pdf'],capture_output=True,text=True).stdout).group(1))
txt=[subprocess.run(['pdftotext','-f',str(i),'-l',str(i),'-layout','Capstone_Report.pdf','-'],capture_output=True,text=True).stdout for i in range(1,n+1)]
for h in heads:
    if h in ("DECLARATION","ACKNOWLEDGEMENT","ABSTRACT","TABLE OF CONTENTS"): continue
    for i,t in enumerate(txt,1):
        if i<=4: continue
        if any(l.strip()==h for l in t.splitlines()): pages[h]=i; break
print(pages); json.dump(pages,open('toc_pages.json','w'))
