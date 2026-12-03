' Inicia el Motor de Correccion RIPS en segundo plano (sin ventana de consola)
' y abre la pagina en el navegador. Doble clic para ejecutar.
' La salida del servidor queda en %TEMP%\servidor_rips.log

Option Explicit
Dim sh, carpeta, log, url

Set sh = CreateObject("WScript.Shell")
carpeta = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
log = sh.ExpandEnvironmentStrings("%TEMP%") & "\servidor_rips.log"
url = "http://127.0.0.1:5000"

Function ServidorActivo()
    On Error Resume Next
    Dim http
    Set http = CreateObject("MSXML2.ServerXMLHTTP")
    http.setTimeouts 1000, 1000, 1000, 1000
    http.Open "GET", url, False
    http.Send
    ServidorActivo = (Err.Number = 0 And http.Status = 200)
    On Error GoTo 0
End Function

If Not ServidorActivo() Then
    sh.CurrentDirectory = carpeta
    ' 0 = ventana oculta, False = no esperar a que termine
    sh.Run "cmd /c set PYTHONIOENCODING=utf-8&& set PYTHONUNBUFFERED=1&& python app.py > """ & log & """ 2>&1", 0, False

    Dim i
    For i = 1 To 30
        WScript.Sleep 500
        If ServidorActivo() Then Exit For
    Next
End If

sh.Run url
