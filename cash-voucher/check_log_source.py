"""Static transaction contract checks; Excel runtime remains a separate check."""
import sys,re
from oletools.olevba import VBA_Parser
codes={n:c for _,_,n,c in VBA_Parser(sys.argv[1]).extract_macros()}
s=codes['Module1.bas']
flow=s[s.index('Public Sub PrintAndPost()'):s.index('Private Function AvailableLogRow(')]
steps=['logRow = AvailableLogRow(serial, footerRow)','If Not Application.Dialogs(xlDialogPrint).Show Then GoTo Done','WriteLogRow logRow, serial, entity','Set inputBackup = SnapshotVoucherInputs()','ClearVoucherInputs inputBackup','ThisWorkbook.SavePostedVoucher','saveSucceeded = True']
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

wb=codes['ThisWorkbook.cls']
assert 'Public Sub SavePostedVoucher()' in wb
controlled=wb[wb.index('Public Sub SavePostedVoucher()'):]
steps=['Application.EnableEvents = False','PrepareNumber','Me.Save','PendingNumber = False']
positions=[controlled.index(t) for t in steps];assert positions==sorted(positions)
assert 'RestoreNumber' in controlled
assert 'Public Function NextVoucher(' in wb
assert flow.index('nextSerial = ThisWorkbook.NextVoucher(serial)') < flow.index('Application.Dialogs(xlDialogPrint)')
assert 'RestoreVoucherInputs inputBackup' in flow
assert 'If Not cell.HasFormula Then backup.Add' in s
assert 'C5,B6,D6,F6,B10:F21,H10:H21' in s
assert 'MergeArea.ClearContents' in s
print('PASS: direct controlled save independent of events, input backup/reset/restore, next-number preflight.')
