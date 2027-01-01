Option Explicit
Const DUCKAI_API_URL = "http://127.0.0.1:18080/v1/models"

Dim shell, fso, env, rootDir, runtimeDir, duckExe, monitor, reader, delay, ready
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
Set env = shell.Environment("Process")

monitor = False
If WScript.Arguments.Count > 0 Then
    If LCase(WScript.Arguments(0)) = "--self-test" Then WScript.Quit 0
    monitor = (LCase(WScript.Arguments(0)) = "--monitor")
End If

rootDir = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\ResearchTools"
runtimeDir = rootDir & "\DuckAI"
duckExe = runtimeDir & "\duck2api-main.exe"

reader = rootDir & "\ResearchToolsReader.exe"
delay = 5000
Do
    If Not fso.FileExists(duckExe) Then WScript.Quit 2
    If fso.FileExists(reader) Then
        If Not ProcessExistsAtPath(reader) Then
            shell.CurrentDirectory = rootDir
            shell.Run Chr(34) & reader & Chr(34), 0, False
        End If
    End If
    ready = ApiReady()
    If Not ready Then
        If Not ProcessExistsAtPath(duckExe) Then
            shell.CurrentDirectory = runtimeDir
            env("SERVER_HOST") = "127.0.0.1"
            env("SERVER_PORT") = "18080"
            shell.Run Chr(34) & duckExe & Chr(34), 0, False
            env.Remove "SERVER_HOST"
            env.Remove "SERVER_PORT"
        End If
    End If
    If Not monitor Then Exit Do
    If ready Then delay = 15000
    WScript.Sleep delay
    If Not ready And delay < 60000 Then delay = delay * 2
Loop
WScript.Quit 0

Function ProcessExistsAtPath(executablePath)
    Dim service, processes, process
    ProcessExistsAtPath = False
    Set service = GetObject("winmgmts:\\.\root\cimv2")
    Set processes = service.ExecQuery("SELECT * FROM Win32_Process WHERE Name='duck2api-main.exe' OR Name='ResearchToolsReader.exe'")
    If Err.Number = 0 Then
        For Each process In processes
            If LCase(CStr(process.ExecutablePath)) = LCase(CStr(executablePath)) Then
                ProcessExistsAtPath = True
                Exit For
            End If
        Next
    End If
    Err.Clear
    On Error GoTo 0
End Function

Function ApiReady()
    Dim request, responseBody
    ApiReady = False
    On Error Resume Next
    Set request = CreateObject("WinHttp.WinHttpRequest.5.1")
    request.SetProxy 1
    request.SetTimeouts 1000, 1000, 1000, 2500
    request.Open "GET", DUCKAI_API_URL, False
    request.Send
    If Err.Number = 0 Then
        If request.Status = 200 Then
            responseBody = request.ResponseText
            ApiReady = (InStr(1, responseBody, """data""", vbTextCompare) > 0 And _
                InStr(1, responseBody, """id""", vbTextCompare) > 0)
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Function
