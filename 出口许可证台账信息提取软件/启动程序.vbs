Set fso = CreateObject("Scripting.FileSystemObject")
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
pythonScript = fso.BuildPath(scriptDir, "main.py")
CreateObject("WScript.Shell").Run "pythonw """ & pythonScript & """", 0, False
