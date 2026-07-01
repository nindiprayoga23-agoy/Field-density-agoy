' ============================================================
' Field Density Test - Sand Cone Method (SNI 2828:2011)
' Launcher Script - Double-click to run the application
' ============================================================

Dim objShell, objFSO, strPath, strPython, strScript

Set objShell = CreateObject("WScript.Shell")
Set objFSO = CreateObject("Scripting.FileSystemObject")

' Get the directory where this VBS file is located
strPath = objFSO.GetParentFolderName(WScript.ScriptFullName)

' Check for virtual environment Python first, then system Python
If objFSO.FileExists(strPath & "\.venv\Scripts\pythonw.exe") Then
    strPython = """" & strPath & "\.venv\Scripts\pythonw.exe" & """"
ElseIf objFSO.FileExists(strPath & "\.venv\Scripts\python.exe") Then
    strPython = """" & strPath & "\.venv\Scripts\python.exe" & """"
Else
    strPython = "pythonw"
End If

strScript = """" & strPath & "\main.py" & """"

' Launch without console window
objShell.Run strPython & " " & strScript, 0, False

Set objShell = Nothing
Set objFSO = Nothing
