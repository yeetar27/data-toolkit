' Starts the automatic reports with NO window. Double-click it once; it keeps running in the background.
' To switch it off, double-click 'Stop automatic reports.bat'.
Option Explicit
Dim sh, fso, folder, tmp, ret, text, lines, i, exe, pyw, ts
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
folder = fso.GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = folder
tmp = sh.ExpandEnvironmentStrings("%TEMP%") & "\toolkit_python_check.txt"
If fso.FileExists(tmp) Then fso.DeleteFile tmp, True

' 1. Ask the SAME "python" that the other launchers use: can it load the libraries, and where is it?
'    (A PC can have several Pythons, so we must not guess. Hidden, and we wait for the answer.)
ret = sh.Run("cmd /c python -c ""import sys, pandas, openpyxl, dateutil; print(sys.executable)"" > """ & tmp & """ 2>&1", 0, True)
text = ""
If fso.FileExists(tmp) Then
  Set ts = fso.OpenTextFile(tmp, 1)
  If Not ts.AtEndOfStream Then text = ts.ReadAll
  ts.Close
End If
text = Trim(text)

If ret <> 0 Or text = "" Then
  If text = "" Then text = "(no details - is Python installed and added to PATH?)"
  If Len(text) > 700 Then text = Right(text, 700)
  MsgBox "Could not start the automatic reports." & vbCrLf & vbCrLf & "Python said:" & vbCrLf & text & vbCrLf & vbCrLf & _
         "If it says 'No module named ...', open a normal Command Prompt in this folder and run:  pip install -r requirements.txt", 48, "Data Toolkit"
  WScript.Quit 1
End If

' 2. The last line printed is the path of the working python.exe; use the matching pythonw.exe (no window).
lines = Split(Replace(text, vbCr, ""), vbLf)
exe = ""
For i = UBound(lines) To 0 Step -1
  If Trim(lines(i)) <> "" Then
    exe = Trim(lines(i))
    Exit For
  End If
Next
pyw = Replace(exe, "python.exe", "pythonw.exe", 1, -1, 1)
If Not fso.FileExists(pyw) Then pyw = exe

' 3. Start the watcher with no window (0 = hidden, False = do not wait for it).
sh.Run """" & pyw & """ """ & folder & "\toolkit.py"" watch --hidden", 0, False
