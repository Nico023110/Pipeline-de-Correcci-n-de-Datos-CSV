' Detiene el Motor de Correccion RIPS que corre en segundo plano (puerto 5000).
' Doble clic para ejecutar.

Option Explicit
Dim sh
Set sh = CreateObject("WScript.Shell")
sh.Run "powershell -NoProfile -WindowStyle Hidden -Command ""Get-NetTCPConnection -LocalPort 5000 -State Listen -ErrorAction SilentlyContinue | ForEach-Object { Stop-Process -Id $_.OwningProcess -Force }""", 0, True
MsgBox "Servidor RIPS detenido.", vbInformation, "Motor de Correccion RIPS"
