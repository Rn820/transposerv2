Attribute VB_Name = "TransposeEmails"
' Excel VBA Macro for Email Transposer
' This macro calls the Python script to transpose emails
' Add this to your Excel workbook's VBA module

Sub TransposeEmails()
    ' Get current workbook path
    Dim excelPath As String
    excelPath = ThisWorkbook.FullName
    
    ' Get emails folder (same directory as Excel file by default)
    Dim emailsFolder As String
    emailsFolder = ThisWorkbook.Path & "\Emails"
    
    ' Get Python script path (same directory as Excel file)
    Dim scriptPath As String
    scriptPath = ThisWorkbook.Path & "\email_transposer.py"
    
    ' Check if script exists
    If Dir(scriptPath) = "" Then
        MsgBox "email_transposer.py not found in: " & ThisWorkbook.Path, vbCritical
        Exit Sub
    End If
    
    ' Get Python executable (try common locations)
    Dim pythonExe As String
    pythonExe = ""
    
    ' Try to find Python
    If Dir("C:\Python39\python.exe") <> "" Then
        pythonExe = "C:\Python39\python.exe"
    ElseIf Dir("C:\Python310\python.exe") <> "" Then
        pythonExe = "C:\Python310\python.exe"
    ElseIf Dir("C:\Python311\python.exe") <> "" Then
        pythonExe = "C:\Python311\python.exe"
    ElseIf Dir("C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python39\python.exe") <> "" Then
        pythonExe = "C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python39\python.exe"
    ElseIf Dir("C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python310\python.exe") <> "" Then
        pythonExe = "C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python310\python.exe"
    Else
        ' Try python from PATH
        pythonExe = "python"
    End If
    
    ' Build command
    Dim cmd As String
    cmd = """" & pythonExe & """ """ & scriptPath & """ --emails """ & emailsFolder & """ --excel """ & excelPath & """"
    
    ' Show status
    Application.StatusBar = "Processing emails..."
    Application.ScreenUpdating = False
    
    ' Run Python script
    Dim result As Long
    result = Shell(cmd, vbHide)
    
    ' Wait a moment for processing
    Application.Wait Now + TimeValue("00:00:05")
    
    ' Refresh Excel
    Application.ScreenUpdating = True
    Application.StatusBar = False
    
    ' Reload workbook to see new data
    ThisWorkbook.RefreshAll
    
    MsgBox "Email transposition complete! Check the table for new rows.", vbInformation
End Sub

Sub TransposeAllEmails()
    ' Process all emails (ignore processed list)
    Dim excelPath As String
    excelPath = ThisWorkbook.FullName
    
    Dim emailsFolder As String
    emailsFolder = ThisWorkbook.Path & "\Emails"
    
    Dim scriptPath As String
    scriptPath = ThisWorkbook.Path & "\email_transposer.py"
    
    If Dir(scriptPath) = "" Then
        MsgBox "email_transposer.py not found in: " & ThisWorkbook.Path, vbCritical
        Exit Sub
    End If
    
    Dim pythonExe As String
    pythonExe = "python"  ' Try from PATH
    
    Dim cmd As String
    cmd = """" & pythonExe & """ """ & scriptPath & """ --emails """ & emailsFolder & """ --excel """ & excelPath & """ --all"""
    
    Application.StatusBar = "Processing all emails..."
    Application.ScreenUpdating = False
    
    Shell cmd, vbHide
    
    Application.Wait Now + TimeValue("00:00:05")
    
    Application.ScreenUpdating = True
    Application.StatusBar = False
    ThisWorkbook.RefreshAll
    
    MsgBox "All emails processed!", vbInformation
End Sub
