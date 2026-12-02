"""Static transaction contract checks; Excel runtime remains a separate check."""
import sys,re
from oletools.olevba import VBA_Parser
codes={n:c for _,_,n,c in VBA_Parser(sys.argv[1]).extract_macros()}
s=codes['Module1.bas']
flow=s[s.index('Public Sub PrintAndPDF()'):s.index('Private Function AvailableLogRow(')]
steps=['logRow = AvailableLogRow(serial, footerRow)','Sheet1.ExportAsFixedFormat','If Not Application.Dialogs(xlDialogPrint).Show Then GoTo Done','Name tempPath As pdfPath','WriteLogRow logRow, serial, entity','ThisWorkbook.Save','saveSucceeded = True']
positions=[flow.index(t) for t in steps];assert positions==sorted(positions)
assert 'If logAdded And Not saveSucceeded Then' in flow
assert 'Sheet2.Rows(logRow).Delete' in flow
assert '.Formula = rowBackup' in flow and '.Formula = footerBackup' in flow
assert 'If eventsCaptured Then Application.EnableEvents = oldEvents' in flow
assert 'Sheet2.Rows(footerRow).Insert Shift:=xlShiftDown' in flow
assert 'Sheet2.Cells(footerRow, 6).Formula = "=SUM(F4:F" & (footerRow - 1)' in flow
assert 'If insertedRow Then Sheet2.Cells(footerRow, 7).Formula = Replace(' in flow
assert 'StrComp(Trim$(CStr(Sheet2.Cells(r, 2).Value2)), Trim$(serial), vbTextCompare)' in s
assert 'Application.CountA(Sheet2.Range("B" & r & ":G" & r)) = 0' in s
for index,value in [(1,'serial'),(2,'Sheet1.Range("G4").Value2'),(3,'entity'),(4,'Left$(summary, 32767)'),(5,'Sheet1.Range("G22").Value2'),(6,'Sheet1.Range("G7").Value2')]:assert f'record(1, {index}) = {value}' in s
assert 'For r = 10 To 21' in s
for name,c in codes.items():
 procedures=re.findall(r'^(?:Public |Private )?(?:Sub|Function) (\w+)',c,re.M|re.I)
 assert len(procedures)==len(set(n.lower() for n in procedures)),name
print('PASS: preflight duplicate guard, output/save order, field mapping, capacity growth, totals, rollback and event restoration.')
