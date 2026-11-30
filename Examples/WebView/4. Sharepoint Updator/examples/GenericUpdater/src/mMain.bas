Attribute VB_Name = "mMain"

'@module
'@description Generic updater workbook entry points.
'@aidate 2026-11-26
'@aidesc AI added output sheet clearing, the file uploader workbook entry points, and the extension setting.
Option Explicit

Private fileActionRunning As Boolean

'Demo entry point for GenericUpdater.
'Point PatchData at a headered table with ID, optional Type (Create|Update), and field columns.
'Blank cells skip the field; type the word null to clear it.
Public Sub mainRunGenericUpdater()
  shOutput.Cells.Clear
  Dim SiteURL As String: SiteURL = shInput.Range("SITE_URL").Text
  Dim ListTitle As String: ListTitle = shInput.Range("LIST_NAME").Text
  Dim PatchData As Range: Set PatchData = shInput.ListObjects("DataToUpdate").Range
  Dim Dest As Range: Set Dest = shOutput.Range("A1")

  Dim results As Variant: results = GenericUpdater.UpdateList(SiteURL, ListTitle, PatchData)
  Call GenericUpdater.DumpResults(results, Dest)
  MsgBox "Jobs done"
End Sub

'Fetch writable SharePoint fields and add any missing columns to DataToUpdate (keeps existing data).
Public Sub mainFetchFields()
  Dim SiteURL As String: SiteURL = shInput.Range("SITE_URL").Text
  Dim ListTitle As String: ListTitle = shInput.Range("LIST_NAME").Text
  Dim Table As ListObject: Set Table = shInput.ListObjects("DataToUpdate")

  Dim added As Long: added = GenericUpdater.EnsureTableFields(SiteURL, ListTitle, Table)
  MsgBox "Added " & CStr(added) & " column(s) to DataToUpdate."
End Sub

'Run document library creates and updates from the File Upload worksheet.
Public Sub mainRunFileUploader()
  If fileActionRunning Then Exit Sub
  Dim sheet As Worksheet: Set sheet = ThisWorkbook.Worksheets("File Upload")
  On Error GoTo Failed
  fileActionRunning = True
  sheet.Range("B7").Value = "Processing files..."
  shOutput.Cells.Clear

  Dim files As ListObject: Set files = sheet.ListObjects("FilesToUpdate")
  Dim retainExtension As Boolean
  Select Case LCase$(Trim$(CStr(sheet.Range("B5").Value2)))
    Case "", "yes"
      retainExtension = True
    Case "no"
      retainExtension = False
    Case Else
      Err.Raise 5, "mMain::mainRunFileUploader", "Choose Yes or No for Retain extension."
  End Select
  Dim results As Variant
  results = GenericUpdater.UpdateFiles(CStr(sheet.Range("B2").Value2), CStr(sheet.Range("B3").Value2), _
    files.Range, CStr(sheet.Range("B4").Value2), retainExtension)
  GenericUpdater.DumpResults results, shOutput.Range("A1")
  sheet.Range("B7").Value = "Finished. See Outputs for each row's result."
  fileActionRunning = False
  Exit Sub
Failed:
  fileActionRunning = False
  sheet.Range("B7").Value = Err.Description
End Sub

'Append writable SharePoint document library fields to the File Upload table.
Public Sub mainFetchFileFields()
  If fileActionRunning Then Exit Sub
  Dim sheet As Worksheet: Set sheet = ThisWorkbook.Worksheets("File Upload")
  On Error GoTo Failed
  fileActionRunning = True
  Dim added As Long
  added = GenericUpdater.EnsureFileTableFields(CStr(sheet.Range("B2").Value2), CStr(sheet.Range("B3").Value2), _
    sheet.ListObjects("FilesToUpdate"))
  sheet.Range("B7").Value = "Added " & CStr(added) & " metadata column(s)."
  fileActionRunning = False
  Exit Sub
Failed:
  fileActionRunning = False
  sheet.Range("B7").Value = Err.Description
End Sub
