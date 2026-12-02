"""Focused source checks; does not replace Excel/VBE compilation."""
import re,sys,zipfile
from pathlib import Path
from oletools.olevba import VBA_Parser
from lxml import etree as E
p=Path(sys.argv[1])
code={n:c for _,_,n,c in VBA_Parser(str(p)).extract_macros()}
s=code['Module1.bas']
# Scale and Base are VBA keywords and must not appear as bare variable/parameter names.
reserved={'scale','base'}
for name in re.findall(r'\b(?:ByVal|ByRef|Dim|,)\s+([A-Za-z_]\w*)\s+As\b',s,re.I):
 assert name.lower() not in reserved,'Reserved VBA identifier: '+name
procedures=re.findall(r'^(?:Public |Private )?(?:Function|Sub)\s+(\w+)\s*\(',s,re.M|re.I)
assert len(procedures)==len(set(n.lower() for n in procedures))
assert 'ScaleAmountWords' in procedures
assert re.search(r'part\s*=\s*ScaleAmountWords\(groups\(i\), i, followingCurrency And lowest = i\)',s)
assert not re.search(r'\bScaleGroup\b',s)
assert 'Public Sub PrintAndPost()' in s
assert not any(term in s for term in ['ExportAsFixedFormat', 'xlTypePDF', 'pdfPath', 'tempPath', 'Kill tempPath'])
assert 'Sheet1.Range("C5")' in s
cases=re.findall(r'^\s*Case (\d+):',s,re.M);assert len(cases)==len(set(cases))
z=zipfile.ZipFile(p);d=E.fromstring(z.read('xl/drawings/drawing1.xml'))
ns={'x':'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing','a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
a=d.find('x:oneCellAnchor',ns)
assert a.findtext('x:from/x:col',namespaces=ns)=='7'
assert a.findtext('x:from/x:row',namespaces=ns)=='0'
assert a.find('x:sp',ns).get('macro')=='[0]!Module1.PrintAndPost'
assert a.find('x:clientData',ns).get('fPrintsWithSheet')=='0'
assert a.find('x:sp/x:spPr/a:solidFill/a:srgbClr',ns).get('val')=='28704D'
print('PASS: reserved identifier regression, function binding, print-only action, header button anchor and print exclusion.')
