' -----------------------------------------------------------------------------
' LiteTask - part of LiteSuite. Released under The Unlicense (see LICENSE).
' File:    TaskLockOwner.vb
' Author:  LiteTask contributors
' Date:    2026-11-30
' Purpose: Record of the run that holds a task lock. The lock is a named
'          semaphore shared by every LiteTask process (service, interface,
'          manual runs); a semaphore has no owner, so a process that cannot
'          take the lock could not tell a long but healthy run from a hung one.
'          The holder now writes a small file (LiteTaskData\locks) with its
'          process id, process start time, run start and configured timeout,
'          and removes it when it releases the lock. The lock itself and the
'          mutual exclusion are unchanged.
' -----------------------------------------------------------------------------
Imports System.Globalization
Imports System.IO
Imports System.Text

Namespace LiteTask

    Public NotInheritable Class TaskLockOwner

        Public Property TaskName As String
        Public Property ProcessId As Integer
        ''' Start time of the owning process: guards against a reused process id
        Public Property ProcessStartTime As DateTime
        Public Property RunStartTime As DateTime
        ''' Configured timeout of the run (sum of the action timeouts)
        Public Property TimeoutMinutes As Integer

        Public ReadOnly Property Deadline As DateTime
            Get
                Return RunStartTime.AddMinutes(TimeoutMinutes)
            End Get
        End Property

        ''' Record for a run of the current process
        Public Shared Function ForCurrentProcess(taskName As String, runStartTime As DateTime, timeoutMinutes As Integer) As TaskLockOwner
            Dim startTime As DateTime
            Using current = Process.GetCurrentProcess()
                startTime = current.StartTime
            End Using
            Return New TaskLockOwner With {
                .TaskName = taskName,
                .ProcessId = Environment.ProcessId,
                .ProcessStartTime = startTime,
                .RunStartTime = runStartTime,
                .TimeoutMinutes = timeoutMinutes
            }
        End Function

        Public Function Serialize() As String
            Dim sb As New StringBuilder()
            sb.AppendLine("TaskName=" & TaskName)
            sb.AppendLine("ProcessId=" & ProcessId.ToString(CultureInfo.InvariantCulture))
            sb.AppendLine("ProcessStartTime=" & ProcessStartTime.ToString("o", CultureInfo.InvariantCulture))
            sb.AppendLine("RunStartTime=" & RunStartTime.ToString("o", CultureInfo.InvariantCulture))
            sb.AppendLine("TimeoutMinutes=" & TimeoutMinutes.ToString(CultureInfo.InvariantCulture))
            Return sb.ToString()
        End Function

        ''' Returns Nothing when the text is not a complete record
        Public Shared Function Parse(text As String) As TaskLockOwner
            If String.IsNullOrWhiteSpace(text) Then Return Nothing
            Dim values As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            For Each line In text.Split({ControlChars.Cr, ControlChars.Lf}, StringSplitOptions.RemoveEmptyEntries)
                Dim i = line.IndexOf("="c)
                If i > 0 Then values(line.Substring(0, i).Trim()) = line.Substring(i + 1).Trim()
            Next

            Dim pid, timeout As Integer
            Dim processStart, runStart As DateTime
            Dim name As String = Nothing
            If Not values.TryGetValue("TaskName", name) Then Return Nothing
            If Not values.ContainsKey("ProcessId") OrElse
               Not Integer.TryParse(values("ProcessId"), NumberStyles.Integer, CultureInfo.InvariantCulture, pid) Then Return Nothing
            If Not values.ContainsKey("TimeoutMinutes") OrElse
               Not Integer.TryParse(values("TimeoutMinutes"), NumberStyles.Integer, CultureInfo.InvariantCulture, timeout) Then Return Nothing
            If Not values.ContainsKey("ProcessStartTime") OrElse
               Not DateTime.TryParse(values("ProcessStartTime"), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, processStart) Then Return Nothing
            If Not values.ContainsKey("RunStartTime") OrElse
               Not DateTime.TryParse(values("RunStartTime"), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, runStart) Then Return Nothing

            Return New TaskLockOwner With {
                .TaskName = name,
                .ProcessId = pid,
                .ProcessStartTime = processStart,
                .RunStartTime = runStart,
                .TimeoutMinutes = timeout
            }
        End Function

        ''' File of a task in the lock directory (invalid file name characters replaced)
        Public Shared Function FilePath(directory As String, taskName As String) As String
            Dim safe = New String(If(taskName, "").Select(Function(c) If(Path.GetInvalidFileNameChars().Contains(c), "_"c, c)).ToArray())
            Return Path.Combine(directory, safe & ".lock")
        End Function

        Public Shared Sub Write(directory As String, owner As TaskLockOwner)
            IO.Directory.CreateDirectory(directory)
            File.WriteAllText(FilePath(directory, owner.TaskName), owner.Serialize(), Encoding.UTF8)
        End Sub

        ''' Nothing when there is no record (or not one for this task)
        Public Shared Function Read(directory As String, taskName As String) As TaskLockOwner
            Dim file = FilePath(directory, taskName)
            If Not IO.File.Exists(file) Then Return Nothing
            Dim owner = Parse(IO.File.ReadAllText(file, Encoding.UTF8))
            If owner Is Nothing OrElse Not String.Equals(owner.TaskName, taskName, StringComparison.Ordinal) Then Return Nothing
            Return owner
        End Function

        ''' Removes the record only if it belongs to the given process
        Public Shared Sub Delete(directory As String, taskName As String, processId As Integer)
            Dim owner = Read(directory, taskName)
            If owner Is Nothing OrElse owner.ProcessId <> processId Then Return
            IO.File.Delete(FilePath(directory, taskName))
        End Sub

        ''' True when the owning process is still running. A process id reused by
        ''' another program (different start time) counts as ended. When the start
        ''' time cannot be read (process of another account), the process is
        ''' considered alive: the run then only raises an alert once overdue.
        Public Function IsProcessAlive() As Boolean
            Try
                Using p = Process.GetProcessById(ProcessId)
                    If p.HasExited Then Return False
                    Try
                        Return Math.Abs((p.StartTime - ProcessStartTime).TotalSeconds) < 2
                    Catch ex As Exception When TypeOf ex Is ComponentModel.Win32Exception OrElse TypeOf ex Is InvalidOperationException
                        Return True
                    End Try
                End Using
            Catch ex As ArgumentException
                Return False ' no process with this id
            Catch ex As InvalidOperationException
                Return False
            Catch ex As ComponentModel.Win32Exception
                Return True ' exists, not accessible
            End Try
        End Function

    End Class

End Namespace
