Set oShell = CreateObject("WScript.Shell")
scriptDir = "d:\2_Jan\Numere_loto"
cmd = "cmd /c cd /d """ & scriptDir & """ && python app.py"
oShell.Run cmd, 0, False
