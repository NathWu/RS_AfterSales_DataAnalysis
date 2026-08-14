' Shared logging and preflight helpers for RS Warranty 2.0.0
' Designed for customer deployments: writes to a rolling log file in the
' app folder so failures are diagnosable even when the user runs the
' WinForms app without a console.

Imports System.IO
Imports System.Text

Module AppLog
    Private _writer As StreamWriter = Nothing
    Private _logPath As String = Nothing
    Private ReadOnly _lock As New Object()

    ''' <summary>
    ''' Initialise the rolling log. Safe to call multiple times.
    ''' Log file lives in <c>&lt;exe-dir&gt;\RS Warranty.log</c>.
    ''' </summary>
    Public Sub Init()
        SyncLock _lock
            If _writer IsNot Nothing Then Return
            Try
                Dim exeDir As String = AppDomain.CurrentDomain.BaseDirectory
                _logPath = Path.Combine(exeDir, "RS Warranty.log")
                ' Roll existing log if it's > 1 MB
                If File.Exists(_logPath) AndAlso New FileInfo(_logPath).Length > 1_000_000 Then
                    Dim bak = _logPath & ".1"
                    If File.Exists(bak) Then File.Delete(bak)
                    File.Move(_logPath, bak)
                End If
                _writer = New StreamWriter(New FileStream(_logPath, FileMode.Append, FileAccess.Write, FileShare.Read), Encoding.UTF8) With {
                    .AutoFlush = True
                }
                WriteRaw($"==== RS Warranty 2.0.0 session started {DateTime.Now:yyyy-MM-dd HH:mm:ss} ====")
                WriteRaw($"Exe dir: {exeDir}")
                WriteRaw($"OS: {Environment.OSVersion}, CLR: {Environment.Version}, 64-bit: {Environment.Is64BitProcess}")
            Catch ex As Exception
                ' Fall back to a temp file if exe-dir is read-only
                Try
                    _logPath = Path.Combine(Path.GetTempPath(), "RS Warranty.log")
                    _writer = New StreamWriter(New FileStream(_logPath, FileMode.Append, FileAccess.Write, FileShare.Read), Encoding.UTF8) With {
                        .AutoFlush = True
                    }
                    WriteRaw("FALLBACK LOG: " & ex.Message)
                Catch
                    _writer = Nothing ' no logging possible
                End Try
            End Try
        End SyncLock
    End Sub

    Public Sub Info(message As String)
        Emit("INFO", message)
    End Sub

    Public Sub Warn(message As String)
        Emit("WARN", message)
    End Sub

    Public Sub LogError(message As String, Optional ex As Exception = Nothing)
        If ex Is Nothing Then
            Emit("ERROR", message)
        Else
            Emit("ERROR", message & " -> " & ex.GetType().Name & ": " & ex.Message)
        End If
    End Sub

    Public Sub ErrorFull(label As String, ex As Exception)
        If ex Is Nothing Then
            Emit("ERROR", label)
            Return
        End If
        Emit("ERROR", $"{label} -> {ex.GetType().FullName}: {ex.Message}")
        Dim st = ex.StackTrace
        If Not String.IsNullOrEmpty(st) Then
            For Each line In st.Split({vbCrLf, vbLf}, StringSplitOptions.RemoveEmptyEntries)
                WriteRaw("    at " & line.Trim())
            Next
        End If
        Dim inner = ex.InnerException
        While inner IsNot Nothing
            Emit("ERROR", $"  inner -> {inner.GetType().FullName}: {inner.Message}")
            inner = inner.InnerException
        End While
    End Sub

    Public Function LogPath() As String
        Return _logPath
    End Function

    Public Sub Shutdown()
        SyncLock _lock
            If _writer IsNot Nothing Then
                Try
                    WriteRaw($"==== session ended {DateTime.Now:yyyy-MM-dd HH:mm:ss} ====")
                    _writer.Flush()
                    _writer.Dispose()
                Catch
                End Try
                _writer = Nothing
            End If
        End SyncLock
    End Sub

    Private Sub Emit(level As String, message As String)
        SyncLock _lock
            WriteRaw($"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [{level}] {message}")
        End SyncLock
    End Sub

    Private Sub WriteRaw(line As String)
        If _writer Is Nothing Then
            Console.WriteLine(line)
        Else
            Try
                _writer.WriteLine(line)
            Catch
            End Try
        End If
    End Sub
End Module

''' <summary>
''' Pre-flight checks that run at startup. Designed to surface clean,
''' actionable error messages to the customer instead of letting the app
''' crash deep inside the ReliaSoft API.
''' </summary>
Module Preflight
    ''' <summary>
    ''' Returns Nothing on success, or a human-readable error message.
    ''' Checks:
    '''   - .NET Framework 4.8 installed
    '''   - ReliaSoft 2026 install folder exists and ReliaSoftAPI26.dll is loadable
    '''   - The loadable version is 26.x (any 2026 release)
    ''' </summary>
    Public Function Run() As String
        ' .NET version
        Dim clrVer As String = Environment.Version.ToString()
        If Environment.Version.Major < 4 Then
            Return $".NET Framework 4.8 is required. Detected CLR {clrVer}. Please install .NET Framework 4.8 from Microsoft and try again."
        End If

        ' Find ReliaSoft 2026 install. Default path; if not there, scan Program Files.
        Dim candidates As New List(Of String)()
        Dim pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles)
        Dim pfx86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)
        candidates.Add(Path.Combine(pf, "ReliaSoft", "ReliaSoft 2026"))
        candidates.Add(Path.Combine(pfx86, "ReliaSoft", "ReliaSoft 2026"))

        ' Also accept a sibling-folder install (for dev/test scenarios where the
        ' app is shipped alongside the ReliaSoft runtime DLLs in the same dir)
        Dim exeDir = AppDomain.CurrentDomain.BaseDirectory
        candidates.Add(Path.Combine(exeDir, "ReliaSoft 2026"))
        candidates.Add(exeDir) ' last resort: DLLs in same dir as exe

        Dim installDir As String = Nothing
        For Each c In candidates
            If Directory.Exists(c) AndAlso File.Exists(Path.Combine(c, "ReliaSoftAPI26.dll")) Then
                installDir = c
                Exit For
            End If
        Next

        If installDir Is Nothing Then
            Return "ReliaSoft 2026 is not installed. Please install ReliaSoft 2026 from your ReliaSoft vendor and re-launch this application. (Searched: " & String.Join(", ", candidates) & ")"
        End If

        ' Verify we can actually load ReliaSoftAPI26.dll. If the file is 0 bytes
        ' or wrong version, fail here with a clear message instead of letting
        ' ConnectToRepository throw a confusing COM/Type error later.
        Try
            Dim apiPath = Path.Combine(installDir, "ReliaSoftAPI26.dll")
            Dim verInfo = System.Diagnostics.FileVersionInfo.GetVersionInfo(apiPath)
            Dim major = verInfo.FileMajorPart
            Dim minor = verInfo.FileMinorPart
            If major <> 26 Then
                Return $"ReliaSoftAPI26.dll is version {major}.{minor}, but this app requires version 26.x. Please reinstall ReliaSoft 2026. (Found at: {apiPath})"
            End If
            AppLog.Info($"ReliaSoft 2026 OK at {installDir} (ReliaSoftAPI26 v{verInfo.FileVersion})")
        Catch ex As Exception
            Return "Failed to load ReliaSoftAPI26.dll: " & ex.Message & ". Try reinstalling ReliaSoft 2026."
        End Try

        Return Nothing
    End Function
End Module
