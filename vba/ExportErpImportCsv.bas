Attribute VB_Name = "ExportErpImportCsv"
Option Explicit

' Generic Enterprise ERP access importer.
' Reads FullName, Email and Role from UserInput, looks up each role in the
' hidden RoleMatrix sheet, and writes one combined CSV with one row per
' user and entitlement: FullName,Email,JobRole,ErpModule,EntitlementCode,Action

Private Const OUTPUT_FILE As String = "erp-import-ready.csv"
Private Const HEADER_ROW As Long = 3   ' UserInput headers sit on row 3

Public Sub ExportErpImportCsv()
    Dim wsIn As Worksheet, wsMx As Worksheet
    On Error GoTo CleanFail

    Set wsIn = ThisWorkbook.Worksheets("UserInput")
    Set wsMx = ThisWorkbook.Worksheets("RoleMatrix")

    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "Please save the workbook before running the export.", vbExclamation, "ERP Access Importer"
        Exit Sub
    End If

    Dim lastIn As Long, lastMx As Long, mapHeader As Long
    lastIn = wsIn.Cells(wsIn.Rows.Count, "A").End(xlUp).Row
    lastMx = wsMx.Cells(wsMx.Rows.Count, "A").End(xlUp).Row

    ' The mapping table starts at the second "JobRole" header on RoleMatrix.
    Dim m As Long
    For m = 2 To lastMx
        If Trim$(wsMx.Cells(m, "A").Value) = "JobRole" Then mapHeader = m: Exit For
    Next m
    If mapHeader = 0 Then
        MsgBox "Could not find the role mapping table on RoleMatrix.", vbCritical, "ERP Access Importer"
        Exit Sub
    End If

    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare

    Dim lines As Collection
    Set lines = New Collection
    lines.Add "FullName,Email,JobRole,ErpModule,EntitlementCode,Action"

    Dim skipped As String
    Dim usersOk As Long, usersSkipped As Long, grants As Long
    Dim r As Long, k As Long
    Dim fullName As String, email As String, role As String, reason As String

    For r = HEADER_ROW + 1 To lastIn
        fullName = Trim$(wsIn.Cells(r, "A").Value)
        email = Trim$(wsIn.Cells(r, "B").Value)
        role = Trim$(wsIn.Cells(r, "C").Value)
        If Len(fullName) = 0 And Len(email) = 0 And Len(role) = 0 Then GoTo NextRow

        reason = ""
        If Len(fullName) = 0 Then
            reason = "Missing FullName"
        ElseIf Not IsValidEmail(email) Then
            reason = "Invalid Email '" & email & "'"
        ElseIf seen.Exists(email) Then
            reason = "Duplicate Email '" & email & "' (first seen on row " & seen(email) & ")"
        ElseIf Len(role) = 0 Or CountRoleRows(wsMx, mapHeader, lastMx, role) = 0 Then
            reason = "Unknown Role '" & role & "'"
        End If

        If Len(reason) > 0 Then
            usersSkipped = usersSkipped + 1
            skipped = skipped & vbCrLf & "  Row " & r & ": " & reason
            GoTo NextRow
        End If

        seen.Add email, r
        usersOk = usersOk + 1

        ' One output row for every entitlement mapped to this role.
        For k = mapHeader + 1 To lastMx
            If StrComp(Trim$(wsMx.Cells(k, "A").Value), role, vbTextCompare) = 0 Then
                lines.Add CsvField(fullName) & "," & CsvField(email) & "," & CsvField(role) & "," & _
                          CsvField(Trim$(wsMx.Cells(k, "B").Value)) & "," & _
                          CsvField(Trim$(wsMx.Cells(k, "C").Value)) & ",GRANT"
                grants = grants + 1
            End If
        Next k
NextRow:
    Next r

    Dim outPath As String, f As Integer, i As Long
    outPath = ThisWorkbook.Path & Application.PathSeparator & OUTPUT_FILE
    f = FreeFile
    Open outPath For Output As #f
    For i = 1 To lines.Count
        Print #f, lines(i)
    Next i
    Close #f

    Dim msg As String
    msg = "Export complete." & vbCrLf & vbCrLf & _
          "Users exported:   " & usersOk & vbCrLf & _
          "Entitlement rows: " & grants & vbCrLf & _
          "Users skipped:    " & usersSkipped & vbCrLf & vbCrLf & _
          "Saved to: " & outPath
    If usersSkipped > 0 Then msg = msg & vbCrLf & vbCrLf & "Skipped rows:" & skipped
    MsgBox msg, IIf(usersSkipped > 0, vbExclamation, vbInformation), "ERP Access Importer"
    Exit Sub

CleanFail:
    MsgBox "Export failed: " & Err.Description, vbCritical, "ERP Access Importer"
End Sub

' Counts how many entitlement rows the role has in the mapping table.
Private Function CountRoleRows(ws As Worksheet, mapHeader As Long, lastRow As Long, role As String) As Long
    Dim k As Long, n As Long
    For k = mapHeader + 1 To lastRow
        If StrComp(Trim$(ws.Cells(k, "A").Value), role, vbTextCompare) = 0 Then n = n + 1
    Next k
    CountRoleRows = n
End Function

' Simple email check: text, @, text, dot, text, with no spaces.
Private Function IsValidEmail(ByVal email As String) As Boolean
    Dim at As Long, dot As Long
    If Len(email) = 0 Or InStr(email, " ") > 0 Then Exit Function
    at = InStr(email, "@")
    If at < 2 Then Exit Function
    If InStr(at + 1, email, "@") > 0 Then Exit Function
    dot = InStr(at + 2, email, ".")
    IsValidEmail = (dot > at + 1 And dot < Len(email))
End Function

' Wraps a value in quotes when it contains a comma, quote or line break.
Private Function CsvField(ByVal value As String) As String
    If InStr(value, """") > 0 Or InStr(value, ",") > 0 Or InStr(value, vbCr) > 0 Or InStr(value, vbLf) > 0 Then
        CsvField = """" & Replace(value, """", """""") & """"
    Else
        CsvField = value
    End If
End Function
