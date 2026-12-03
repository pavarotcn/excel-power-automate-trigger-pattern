Attribute VB_Name = "modFollowUp"
'==============================================================================
' modFollowUp - Excel side of the Excel <-> Power Automate trigger-file pattern
'
' What it does (see simulator/exporter.py for a tested Python mirror):
'   1. Reads pending rows from tblOpenClaims (Status is not Exported/Sent).
'   2. Maps SourceVendorCode -> VendorID via tblVendorMap.
'   3. Lets the user tick vendors in frmVendorPicker (human in the loop).
'   4. Writes ONE .xlsx per selected vendor into <BaseFolder>\out\<BatchID>\
'   5. Writes audit columns back: BatchID, Status, ProcessedAt, OutputFile, ErrorMsg
'   6. Writes ONE trigger file <BaseFolder>\trigger\<BatchID>.json
'
' The macro never calls Power Automate or any API. The synced shared folder is
' the only handoff. All data in this demo is fictional.
'
' Setup: workbook needs sheets/tables  OpenClaims (tblOpenClaims), VendorMap
' (tblVendorMap), Recipients, Settings (column A = name, column B = value;
' BaseFolder = local synced path, e.g. the SharePoint library root).
'==============================================================================
Option Explicit

Private Const SHEET_CLAIMS As String = "OpenClaims"
Private Const TABLE_CLAIMS As String = "tblOpenClaims"
Private Const TABLE_VENDORMAP As String = "tblVendorMap"
Private Const SHEET_SETTINGS As String = "Settings"
Private Const STATUS_EXPORTED As String = "Exported"
Private Const STATUS_SENT As String = "Sent"
Private Const STATUS_ERROR As String = "Error"

'------------------------------------------------------------------------------
' Entry point - assign to a button or run from the Macros dialog.
'------------------------------------------------------------------------------
Public Sub RunFollowUpExport()
    Dim lo As ListObject
    Dim vendorRows As Object      ' VendorID -> Collection of table row indexes
    Dim vendorNames As Object     ' VendorID -> VendorName
    Dim selected As Collection
    Dim baseFolder As String, batchId As String, batchDir As String
    Dim exported As Collection    ' vendor entries (see ExportVendors)
    Dim errCount As Long, changed As Long, trigMsg As String

    On Error GoTo Fail
    Application.ScreenUpdating = False
    batchId = "BATCH-" & Format(Now, "yyyymmdd-hhnnss")   ' same id Python uses: also stamps unknown-vendor Error rows

    baseFolder = GetSetting("BaseFolder")
    If Len(baseFolder) = 0 Then Err.Raise vbObjectError + 1, , "Settings!BaseFolder is empty"
    If Not FolderExists(baseFolder) Then Err.Raise vbObjectError + 2, , "BaseFolder not found: " & baseFolder

    Set lo = ThisWorkbook.Worksheets(SHEET_CLAIMS).ListObjects(TABLE_CLAIMS)
    Set vendorNames = CreateObject("Scripting.Dictionary")
    Set vendorRows = GroupPendingRows(lo, vendorNames, batchId, errCount, changed)

    If vendorRows.Count = 0 Then
        If changed > 0 Then ThisWorkbook.Save          ' Error rows changed -> keep them
        Application.ScreenUpdating = True
        MsgBox "Nothing to export - no pending rows." & IIf(errCount > 0, vbNewLine & errCount & " row(s) marked Error (see ErrorMsg).", ""), vbInformation
        Exit Sub
    End If

    Set selected = PickVendors(vendorRows, vendorNames)
    If selected Is Nothing Then                         ' user cancelled
        If changed > 0 Then ThisWorkbook.Save
        GoTo Done
    End If

    batchDir = baseFolder & "\out\" & batchId
    EnsureFolder batchDir

    Set exported = New Collection
    ExportVendors lo, vendorRows, vendorNames, selected, batchId, batchDir, exported, errCount

    ThisWorkbook.Save                                   ' 1) audit columns first ...
    If exported.Count > 0 Then
        On Error Resume Next
        WriteTrigger baseFolder, batchId, exported      ' 2) ... then the trigger
        If Err.Number <> 0 Then
            trigMsg = "trigger not written: " & Left$(Err.Description, 220)
            Err.Clear
            On Error GoTo Fail
            MarkExportedAsError lo, vendorRows, exported, batchId, trigMsg, errCount
            ThisWorkbook.Save                           ' rows are Error again -> next run retries them
            Do While exported.Count > 0: exported.Remove 1: Loop   ' nothing was handed off
        End If
        On Error GoTo Fail
    End If
Done:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    If Not selected Is Nothing Then _
        MsgBox "Batch " & batchId & ": " & exported.Count & " vendor file(s), " & errCount & " error row(s)." & _
               IIf(Len(trigMsg) > 0, vbNewLine & trigMsg, ""), IIf(Len(trigMsg) > 0, vbExclamation, vbInformation)
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True                    ' WriteVendorWorkbook may have switched it off
    MsgBox "Export stopped: " & Err.Description, vbExclamation
End Sub

'------------------------------------------------------------------------------
' Group pending rows by VendorID. Rows with an unknown source code get
' Status=Error right away (only rewritten if the message changed).
'------------------------------------------------------------------------------
Private Function GroupPendingRows(lo As ListObject, vendorNames As Object, batchId As String, _
        ByRef errCount As Long, ByRef changed As Long) As Object
    Dim map As Object, d As Object, i As Long, status As String
    Dim code As String, vid As String, msg As String

    Set map = LoadVendorMap(vendorNames)
    Set d = CreateObject("Scripting.Dictionary")

    For i = 1 To lo.ListRows.Count
        status = CStr(CellValue(lo, i, "Status"))
        If Len(CStr(CellValue(lo, i, "ClaimNo"))) > 0 And status <> STATUS_EXPORTED And status <> STATUS_SENT Then
            code = Trim$(CStr(CellValue(lo, i, "SourceVendorCode")))
            If map.Exists(code) Then
                vid = map(code)
                If Not d.Exists(vid) Then d.Add vid, New Collection
                d(vid).Add i
            Else
                msg = "No VendorMap entry for source code '" & code & "'"
                If CStr(CellValue(lo, i, "ErrorMsg")) <> msg Then
                    WriteAudit lo, i, batchId, STATUS_ERROR, "", msg   ' BatchID stamped, like the Python mirror
                    changed = changed + 1
                End If
                errCount = errCount + 1
            End If
        End If
    Next i
    Set GroupPendingRows = d
End Function

'------------------------------------------------------------------------------
' Show the picker. Returns a Collection of VendorIDs, or Nothing if cancelled.
'------------------------------------------------------------------------------
Private Function PickVendors(vendorRows As Object, vendorNames As Object) As Collection
    Dim frm As frmVendorPicker, k As Variant
    Set frm = New frmVendorPicker
    For Each k In vendorRows.Keys
        frm.AddVendor CStr(k), CStr(vendorNames(k)), vendorRows(k).Count
    Next k
    frm.Show vbModal
    If Not frm.Confirmed Then
        Set PickVendors = Nothing
    Else
        Set PickVendors = frm.SelectedVendorIds
    End If
    Unload frm
End Function

'------------------------------------------------------------------------------
' One workbook per selected vendor. A failure is written to ErrorMsg for that
' vendor's rows and the loop continues with the next vendor.
'------------------------------------------------------------------------------
Private Sub ExportVendors(lo As ListObject, vendorRows As Object, vendorNames As Object, _
        selected As Collection, batchId As String, batchDir As String, _
        exported As Collection, ByRef errCount As Long)
    Dim v As Variant, vid As String, fileName As String, fullPath As String
    Dim rowsCol As Collection, r As Variant, total As Double, relPath As String, amt As Variant

    For Each v In selected
        vid = CStr(v)
        Set rowsCol = vendorRows(vid)
        fileName = vid & "_" & SafeName(CStr(vendorNames(vid))) & "_" & batchId & ".xlsx"
        fullPath = batchDir & "\" & fileName
        relPath = "out/" & batchId & "/" & fileName
        On Error Resume Next
        WriteVendorWorkbook lo, rowsCol, fullPath
        If Err.Number <> 0 Then
            Dim m As String: m = Left$(Err.Description, 250)
            Application.DisplayAlerts = True
            Err.Clear
            On Error GoTo 0
            For Each r In rowsCol
                WriteAudit lo, CLng(r), batchId, STATUS_ERROR, "", m
            Next r
            errCount = errCount + rowsCol.Count
        Else
            On Error GoTo 0
            total = 0
            For Each r In rowsCol
                amt = CellValue(lo, CLng(r), "Amount_THB")
                If IsNumeric(amt) Then total = total + CDbl(amt)
                WriteAudit lo, CLng(r), batchId, STATUS_EXPORTED, relPath, ""
            Next r
            ' fields separated by vbTab: vendor_id, name, slug (sanitized folder name), file, rows, total
            exported.Add vid & vbTab & CStr(vendorNames(vid)) & vbTab & SafeName(CStr(vendorNames(vid))) & vbTab & _
                         relPath & vbTab & rowsCol.Count & vbTab & InvariantNumber(total)
        End If
    Next v
End Sub

' Copy business columns (everything except the 5 audit columns) into a new file.
Private Sub WriteVendorWorkbook(lo As ListObject, rowsCol As Collection, fullPath As String)
    Dim wb As Workbook, ws As Worksheet, c As Long, outCol As Long, r As Variant, outRow As Long
    Set wb = Workbooks.Add
    On Error GoTo Cleanup
    Set ws = wb.Worksheets(1)
    ws.Name = "OpenClaims"
    outCol = 0
    For c = 1 To lo.ListColumns.Count
        If Not IsAuditColumn(lo.ListColumns(c).Name) Then
            outCol = outCol + 1
            ws.Cells(1, outCol).Value = lo.ListColumns(c).Name
            outRow = 1
            For Each r In rowsCol
                outRow = outRow + 1
                ws.Cells(outRow, outCol).Value = lo.DataBodyRange.Cells(CLng(r), c).Value
                ws.Cells(outRow, outCol).NumberFormat = lo.DataBodyRange.Cells(CLng(r), c).NumberFormat
            Next r
        End If
    Next c
    ws.Rows(1).Font.Bold = True
    ws.Columns.AutoFit
    Application.DisplayAlerts = False
    wb.SaveAs fullPath, xlOpenXMLWorkbook
    Application.DisplayAlerts = True
Cleanup:
    Application.DisplayAlerts = True
    Dim e As Long, s As String: e = Err.Number: s = Err.Description
    wb.Close SaveChanges:=False
    If e <> 0 Then Err.Raise e, , s
End Sub

'------------------------------------------------------------------------------
' Trigger file: written as .tmp (UTF-8, no BOM) then renamed to .json so the
' flow never fires on a half-written file.
'------------------------------------------------------------------------------
Private Sub WriteTrigger(baseFolder As String, batchId As String, exported As Collection)
    Dim json As String, parts() As String, i As Long, total As Long, rc As Long
    Dim dir As String, tmpPath As String, finalPath As String

    dir = baseFolder & "\trigger"
    EnsureFolder dir
    json = "{" & vbLf & "  ""schema_version"": 1," & vbLf & _
           "  ""batch_id"": """ & batchId & """," & vbLf & _
           "  ""created_at"": """ & NowText() & """," & vbLf & _
           "  ""vendors"": [" & vbLf
    For i = 1 To exported.Count
        parts = Split(exported(i), vbTab)
        rc = CLng(parts(4))
        total = total + rc
        json = json & "    {""vendor_id"": """ & JsonEsc(parts(0)) & """, ""vendor_name"": """ & JsonEsc(parts(1)) & _
               """, ""vendor_slug"": """ & JsonEsc(parts(2)) & """, ""file"": """ & JsonEsc(parts(3)) & _
               """, ""row_count"": " & CStr(rc) & ", ""total_amount_thb"": " & parts(5) & "}" & _
               IIf(i < exported.Count, ",", "") & vbLf
    Next i
    json = json & "  ]," & vbLf & "  ""total_rows"": " & total & vbLf & "}"

    tmpPath = dir & "\" & batchId & ".json.tmp"
    finalPath = dir & "\" & batchId & ".json"
    WriteUtf8NoBom tmpPath, json
    Name tmpPath As finalPath
End Sub

Private Sub WriteUtf8NoBom(path As String, text As String)
    Dim s As Object, b As Object
    Set s = CreateObject("ADODB.Stream")
    s.Type = 2: s.Charset = "utf-8": s.Open: s.WriteText text
    s.Position = 0: s.Type = 1: s.Position = 3          ' skip the 3-byte BOM
    Set b = CreateObject("ADODB.Stream")
    b.Type = 1: b.Open: s.CopyTo b
    b.SaveToFile path, 2                                  ' 2 = overwrite
    b.Close: s.Close
End Sub

'------------------------------------------------------------------------------
' Helpers
'------------------------------------------------------------------------------
' Locale-invariant helpers: ":" in a Format string is the LOCAL time separator and
' Format(x,"0.00") uses the local decimal separator, so escape / replace them.
Private Function NowText() As String
    NowText = Format(Now, "yyyy-mm-dd hh\:nn\:ss")
End Function

Private Function InvariantNumber(d As Double) As String
    InvariantNumber = Replace(Replace(Format(d, "0.00"), ",", "."), " ", "")   ' JSON always uses "."
End Function

' Rows whose vendor file was written but whose trigger could not be: back to Error.
Private Sub MarkExportedAsError(lo As ListObject, vendorRows As Object, exported As Collection, _
        batchId As String, msg As String, ByRef errCount As Long)
    Dim i As Long, vid As String, r As Variant
    For i = 1 To exported.Count
        vid = Split(exported(i), vbTab)(0)
        For Each r In vendorRows(vid)
            WriteAudit lo, CLng(r), batchId, STATUS_ERROR, "", msg
            errCount = errCount + 1
        Next r
    Next i
End Sub

Private Sub WriteAudit(lo As ListObject, rowIdx As Long, batchId As String, status As String, _
        outFile As String, errMsg As String)
    SetCell lo, rowIdx, "BatchID", batchId
    SetCell lo, rowIdx, "Status", status
    SetCell lo, rowIdx, "ProcessedAt", NowText()
    SetCell lo, rowIdx, "OutputFile", outFile
    SetCell lo, rowIdx, "ErrorMsg", errMsg
End Sub

Private Function CellValue(lo As ListObject, rowIdx As Long, colName As String) As Variant
    CellValue = lo.ListColumns(colName).DataBodyRange.Cells(rowIdx, 1).Value
End Function

Private Sub SetCell(lo As ListObject, rowIdx As Long, colName As String, v As Variant)
    lo.ListColumns(colName).DataBodyRange.Cells(rowIdx, 1).Value = v
End Sub

Private Function IsAuditColumn(n As String) As Boolean
    IsAuditColumn = (n = "BatchID" Or n = "Status" Or n = "ProcessedAt" Or n = "OutputFile" Or n = "ErrorMsg")
End Function

' SourceCode -> VendorID dictionary; also fills VendorID -> VendorName.
Private Function LoadVendorMap(vendorNames As Object) As Object
    Dim d As Object, lo As ListObject, i As Long, vid As String
    Set d = CreateObject("Scripting.Dictionary")
    Set lo = ThisWorkbook.Worksheets("VendorMap").ListObjects(TABLE_VENDORMAP)
    For i = 1 To lo.ListRows.Count
        vid = Trim$(CStr(CellValue(lo, i, "VendorID")))
        d(Trim$(CStr(CellValue(lo, i, "SourceCode")))) = vid
        vendorNames(vid) = Trim$(CStr(CellValue(lo, i, "VendorName")))
    Next i
    Set LoadVendorMap = d
End Function

' Settings sheet: column A = name, column B = value (no hard-coded user paths).
Private Function GetSetting(settingName As String) As String
    Dim ws As Worksheet, r As Variant
    Set ws = ThisWorkbook.Worksheets(SHEET_SETTINGS)
    r = Application.Match(settingName, ws.Columns(1), 0)
    If IsError(r) Then GetSetting = "" Else GetSetting = Trim$(CStr(ws.Cells(r, 2).Value))
    If Right$(GetSetting, 1) = "\" Then GetSetting = Left$(GetSetting, Len(GetSetting) - 1)
End Function

' Strip characters that break SharePoint/OneDrive sync, spaces -> underscore.
Private Function SafeName(s As String) As String
    Dim bad As Variant, ch As Variant
    bad = Array("#", "%", "&", "*", ":", "<", ">", "?", "/", "\", "{", "|", "}", """", "~")
    For Each ch In bad
        s = Replace(s, CStr(ch), "_")
    Next ch
    s = Replace(Trim$(s), " ", "_")
    Do While InStr(s, "__") > 0: s = Replace(s, "__", "_"): Loop
    Do While Left$(s, 1) = "_" Or Left$(s, 1) = ".": s = Mid$(s, 2): Loop
    Do While Right$(s, 1) = "_" Or Right$(s, 1) = ".": s = Left$(s, Len(s) - 1): Loop
    If Len(s) = 0 Then s = "unnamed"
    SafeName = Left$(s, 60)
End Function

Private Function JsonEsc(s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    JsonEsc = s
End Function

' FileSystemObject instead of Dir(): Dir() skips hidden folders.
Private Function FolderExists(path As String) As Boolean
    FolderExists = CreateObject("Scripting.FileSystemObject").FolderExists(path)
End Function

Private Sub EnsureFolder(path As String)
    Dim fso As Object, parent As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(path) Then Exit Sub
    parent = fso.GetParentFolderName(path)
    If Len(parent) > 0 And Not fso.FolderExists(parent) Then EnsureFolder parent
    fso.CreateFolder path
End Sub
