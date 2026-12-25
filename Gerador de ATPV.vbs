Option Explicit
Dim fso, sh, pasta, script, pythonw, cmd
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

pasta = fso.GetParentFolderName(WScript.ScriptFullName)
script = pasta & "\interface.py"
sh.CurrentDirectory = pasta

If Not fso.FileExists(script) Then
  MsgBox "Nao encontrei o arquivo interface.py na pasta:" & vbCrLf & pasta, 16, "Gerador de ATPV"
  WScript.Quit 1
End If

pythonw = AcharPythonw()
If pythonw = "" Then
  MsgBox "Nao encontrei o Python neste computador." & vbCrLf & vbCrLf & "Instale o Python 3 e marque a opcao Add python.exe to PATH.", 16, "Gerador de ATPV"
  WScript.Quit 1
End If

cmd = """" & pythonw & """ """ & script & """"
sh.Run cmd, 0, False

Function AcharPythonw()
  Dim localApp, candidatos, i, saida
  localApp = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%")
  candidatos = Array( _
    localApp & "\Microsoft\WindowsApps\PythonSoftwareFoundation.Python.3.13_qbz5n2kfra8p0\pythonw.exe", _
    localApp & "\Microsoft\WindowsApps\pythonw.exe", _
    localApp & "\Programs\Python\Python314\pythonw.exe", _
    localApp & "\Programs\Python\Python313\pythonw.exe", _
    "C:\Python313\pythonw.exe", _
    "C:\Python314\pythonw.exe" _
  )
  For i = 0 To UBound(candidatos)
    If fso.FileExists(candidatos(i)) Then
      AcharPythonw = candidatos(i)
      Exit Function
    End If
  Next
  On Error Resume Next
  saida = sh.Exec("where pythonw").StdOut.ReadLine
  On Error GoTo 0
  If fso.FileExists(Trim(saida)) Then
    AcharPythonw = Trim(saida)
    Exit Function
  End If
  AcharPythonw = ""
End Function
