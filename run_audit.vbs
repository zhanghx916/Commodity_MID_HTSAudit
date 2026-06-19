CreateObject("WScript.Shell").Run "pythonw " & CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName) & "\skill\scripts\panel.py", 0, False
