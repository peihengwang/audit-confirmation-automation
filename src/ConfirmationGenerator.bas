Attribute VB_Name = "ConfirmationGenerator"
Option Explicit

Public Sub GenerateLetters()
    Dim data As Worksheet, letter As Worksheet, output As Workbook
    Dim lastRow As Long, r As Long, c As Long, count As Long
    Dim company As String, folder As String, fileName As String
    Dim balanceDate As Date, letterDate As Date, fiscalYear As Long
    Dim targetRows As Variant, badChar As Variant
    Dim cellValue As Variant
    Set data = ThisWorkbook.Worksheets("Dashboard")
    On Error GoTo Failed
    If Trim(data.Range("B3").Value) = "" Or Trim(data.Range("B4").Value) = "" Or Trim(data.Range("B7").Value) = "" Or Trim(data.Range("B8").Value) = "" Then
        MsgBox "Complete company, auditor, reply details and currency first."
        Exit Sub
    End If
    If Not IsDate(data.Range("B5").Value) Or Not IsDate(data.Range("B6").Value) Then
        MsgBox "Enter valid dates in B5 and B6."
        Exit Sub
    End If
    balanceDate = CDate(data.Range("B5").Value)
    letterDate = CDate(data.Range("B6").Value)
    If Month(balanceDate) <> 12 Or Day(balanceDate) <> 31 Or letterDate < balanceDate Then
        MsgBox "Use December 31 as the balance date and a later or equal letter date."
        Exit Sub
    End If
    fiscalYear = Year(balanceDate)
    lastRow = 12
    For c = 1 To 7
        lastRow = Application.Max(lastRow, data.Cells(data.Rows.Count, c).End(xlUp).Row)
    Next c
    If lastRow < 13 Then
        MsgBox "No counterparties found."
        Exit Sub
    End If
    ' Check input before creating any files.
    For r = 13 To lastRow
        If Application.CountA(data.Range("A" & r & ":G" & r)) > 0 Then
            If Trim(data.Cells(r, 1).Value) = "" Then
                MsgBox "Missing company name in row " & r
                Exit Sub
            End If
            For c = 2 To 7
                cellValue = data.Cells(r, c).Value
                If IsError(cellValue) Then
                    MsgBox "Invalid amount in row " & r & ", column " & c
                    Exit Sub
                End If
                If Not IsNumeric(cellValue) Or IsEmpty(cellValue) Then
                    MsgBox "Enter a numeric amount (or zero) in row " & r & ", column " & c
                    Exit Sub
                End If
            Next c
        End If
    Next r
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Select output folder"
        If .Show <> -1 Then Exit Sub
        folder = .SelectedItems(1) & Application.PathSeparator
    End With
    targetRows = Array(11, 12, 13, 14, 17, 18)
    Application.ScreenUpdating = False
    For r = 13 To lastRow
        company = Trim(data.Cells(r, 1).Value)
        If company <> "" Then
            ThisWorkbook.Worksheets("Template").Copy
            Set output = ActiveWorkbook
            Set letter = output.Worksheets(1)
            letter.Range("A3").Value = letter.Range("A3").Value & company
            letter.Range("A4").Value = "Audited entity: " & data.Range("B3").Value & vbLf & "Audit firm: " & data.Range("B4").Value & vbLf & letter.Range("A4").Value
            letter.Range("A7").Value = letter.Range("A7").Value & data.Range("B7").Value
            letter.Range("A9").Value = letter.Range("A9").Value & " (" & Format(balanceDate, "yyyy-mm-dd") & ")"
            letter.Range("A15").Value = letter.Range("A15").Value & " (" & fiscalYear & ")"
            letter.Range("C10").Value = letter.Range("C10").Value & " (" & data.Range("B8").Value & ")"
            letter.Range("C16").Value = letter.Range("C10").Value
            For c = 2 To 7
                letter.Cells(targetRows(c - 2), 3).Value = CDbl(data.Cells(r, c).Value)
            Next c
            letter.Range("A20").Value = letter.Range("A20").Value & data.Range("B3").Value
            letter.Range("A21").Value = letter.Range("A21").Value & Format(letterDate, "yyyy-mm-dd")
            With letter.PageSetup
                .PrintArea = "$A$1:$D$29"
                .PaperSize = xlPaperA4
                .Orientation = xlPortrait
                .Zoom = False
                .FitToPagesWide = 1
                .FitToPagesTall = 1
                .CenterHorizontally = True
            End With
            For Each badChar In Array("\", "/", ":", "*", "?", Chr(34), "<", ">", "|")
                company = Replace(company, badChar, "_")
            Next badChar
            fileName = folder & "Confirmation_" & Format(r - 12, "0000") & "_" & Left(company, 80) & "_" & Format(balanceDate, "yyyymmdd") & ".xlsx"
            If Len(Dir(fileName)) > 0 Then
                Err.Raise vbObjectError + 1, , "File already exists: " & fileName
            End If
            output.SaveAs Filename:=fileName, FileFormat:=xlOpenXMLWorkbook
            output.Close SaveChanges:=False
            Set output = Nothing
            count = count + 1
        End If
    Next r
    Application.ScreenUpdating = True
    MsgBox count & " confirmation letters generated."
    Exit Sub
Failed:
    Dim message As String
    message = Err.Description
    On Error Resume Next
    If Not output Is Nothing Then output.Close SaveChanges:=False
    Application.ScreenUpdating = True
    MsgBox "Stopped after " & count & " files. " & message
End Sub
