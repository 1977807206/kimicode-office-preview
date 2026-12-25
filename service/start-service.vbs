Option Explicit
Dim fso, shell, dirPath, scriptPath, cfgPath, pyExe, ts
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
dirPath = fso.GetParentFolderName(WScript.ScriptFullName)
scriptPath = fso.BuildPath(dirPath, "office_preview_service.py")
cfgPath = fso.BuildPath(dirPath, "pythonw.txt")
pyExe = ""
If fso.FileExists(cfgPath) Then
  Set ts = fso.OpenTextFile(cfgPath, 1)
  If Not ts.AtEndOfStream Then pyExe = Trim(ts.ReadAll())
  ts.Close
End If
If pyExe = "" Or Not fso.FileExists(pyExe) Then pyExe = "pythonw.exe"
shell.Run """" & pyExe & """ """ & scriptPath & """", 0, False
