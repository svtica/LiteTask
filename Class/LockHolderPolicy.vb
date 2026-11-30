' -----------------------------------------------------------------------------
' LiteTask - part of LiteSuite. Released under The Unlicense (see LICENSE).
' File:    LockHolderPolicy.vb
' Author:  LiteTask contributors
' Date:    2026-11-30
' Purpose: Decides what a skipped trigger means and writes the alert texts.
'          Kept out of CustomScheduler so it can be unit-tested.
'
'          Before: a task whose triggers were skipped for 15 minutes raised a
'          "previous run is hung" alert, and a run of the same process
'          longer than 15 minutes raised a "stale task" alert, even when the
'          run was healthy, its process alive and its configured timeout far
'          away (for example a catch-up run longer than usual).
'          Now: while the run holding the lock is alive and within its
'          timeout, the skips are only logged. An alert is sent when the run
'          is past its timeout, when its process has ended, or when the holder
'          cannot be identified. The alert gives the running time, the
'          configured timeout and what happens when it is reached.
'          Skipping a trigger while a run is in progress is unchanged.
' -----------------------------------------------------------------------------
Imports System.Text

Namespace LiteTask

    Public Enum LockHolderState
        ''' The run holding the lock is alive and within its timeout: not an incident
        LongRunning
        ''' The run holding the lock is alive but past its configured timeout
        Overdue
        ''' The process that held the lock has ended without releasing it
        OwnerGone
        ''' No record of the holder (older version, or record not written)
        Unknown
    End Enum

    Public Module LockHolderPolicy

        Public Function Classify(owner As TaskLockOwner, ownerAlive As Boolean, now As DateTime) As LockHolderState
            If owner Is Nothing Then Return LockHolderState.Unknown
            If Not ownerAlive Then Return LockHolderState.OwnerGone
            If now > owner.Deadline Then Return LockHolderState.Overdue
            Return LockHolderState.LongRunning
        End Function

        ''' Configured timeout of a task: its actions run one after the other
        Public Function EffectiveTimeout(actions As IEnumerable(Of TaskAction)) As TimeSpan
            If actions Is Nothing OrElse Not actions.Any() Then Return TaskRunner.GetActionTimeout(Nothing)
            Return TimeSpan.FromMinutes(actions.Sum(Function(a) TaskRunner.GetActionTimeout(a).TotalMinutes))
        End Function

        ''' Running time, timeout, deadline and what LiteTask does when it is reached
        Public Function FormatTiming(owner As TaskLockOwner, now As DateTime, killGraceMinutes As Integer) As String
            Dim sb As New StringBuilder()
            Dim runningFor = now - owner.RunStartTime
            sb.AppendLine($"Run Started: {owner.RunStartTime:yyyy-MM-dd HH:mm:ss}")
            sb.AppendLine($"Running For: {runningFor.TotalMinutes:F0} minutes")
            sb.AppendLine($"Configured Timeout: {owner.TimeoutMinutes} minutes (sum of the action timeouts)")
            sb.AppendLine($"Timeout Reached At: {owner.Deadline:yyyy-MM-dd HH:mm:ss}")
            sb.AppendLine($"Forced Recovery At: {owner.Deadline.AddMinutes(killGraceMinutes):yyyy-MM-dd HH:mm:ss}")
            sb.AppendLine($"Owning Process: {owner.ProcessId}")
            sb.AppendLine()
            sb.AppendLine("When an action exceeds its own timeout, LiteTask stops it and the run fails.")
            sb.AppendLine($"If the run still holds the lock {killGraceMinutes} minutes after the task timeout, the process")
            sb.AppendLine("running it kills the processes of the task and releases the lock so the next schedule can run.")
            sb.AppendLine("If the run legitimately needs longer, increase the timeout of its actions.")
            Return sb.ToString()
        End Function

        ''' Subject of the alert for skipped triggers (not used for LongRunning)
        Public Function BlockedAlertSubject(taskName As String, alertNumber As Integer, state As LockHolderState,
                                            owner As TaskLockOwner, skipCount As Integer, now As DateTime) As String
            If state = LockHolderState.Overdue Then
                Return $"ALERT #{alertNumber}: Task Overdue - {taskName} (running {(now - owner.RunStartTime).TotalMinutes:F0} min, timeout {owner.TimeoutMinutes} min, {skipCount} runs skipped)"
            End If
            Return $"ALERT #{alertNumber}: Task Blocked - {taskName} ({skipCount} runs skipped)"
        End Function

        Public Function BlockedAlertBody(taskName As String, alertNumber As Integer, state As LockHolderState,
                                         owner As TaskLockOwner, firstSkip As DateTime, skipCount As Integer,
                                         now As DateTime, repeatMinutes As Integer, killGraceMinutes As Integer) As String
            Dim sb As New StringBuilder()
            sb.AppendLine($"Task '{taskName}' is due but its triggers are being skipped (alert #{alertNumber} for this incident):")
            sb.AppendLine()
            sb.AppendLine($"Skipped Since: {firstSkip:yyyy-MM-dd HH:mm:ss}")
            sb.AppendLine($"Skipped Runs: {skipCount}")
            sb.AppendLine()

            Select Case state
                Case LockHolderState.Overdue
                    sb.AppendLine("The previous run is still in progress and has exceeded its configured timeout.")
                    sb.AppendLine()
                    sb.Append(FormatTiming(owner, now, killGraceMinutes))
                Case LockHolderState.OwnerGone
                    sb.AppendLine($"The process that ran the previous run ({owner.ProcessId}, started {owner.RunStartTime:yyyy-MM-dd HH:mm:ss})")
                    sb.AppendLine("has ended without releasing the task lock. Abandoned locks are released when")
                    sb.AppendLine("LiteTask starts: restart the LiteTask service (or application) to run the task again.")
                Case Else
                    sb.AppendLine("The task lock is held, but the run holding it could not be identified")
                    sb.AppendLine("(no lock owner record: run started by an older version, or record not written).")
                    sb.AppendLine("Check whether another LiteTask process (service, application or manual run) is")
                    sb.AppendLine("running this task. A run past its timeout is stopped by the process running it.")
            End Select

            sb.AppendLine()
            sb.AppendLine($"This alert will repeat every {repeatMinutes} minutes until the task runs again.")
            Return sb.ToString()
        End Function

        ''' Alert for a run of this process that is past its configured timeout
        Public Function OverdueRunAlertSubject(taskName As String, alertNumber As Integer, owner As TaskLockOwner, now As DateTime) As String
            Return $"ALERT #{alertNumber}: Task Overdue - {taskName} (running {(now - owner.RunStartTime).TotalMinutes:F0} min, timeout {owner.TimeoutMinutes} min)"
        End Function

        Public Function OverdueRunAlertBody(taskName As String, alertNumber As Integer, owner As TaskLockOwner,
                                           status As String, lastError As String, now As DateTime,
                                           repeatMinutes As Integer, killGraceMinutes As Integer) As String
            Dim sb As New StringBuilder()
            sb.AppendLine($"Task '{taskName}' is still running past its configured timeout (alert #{alertNumber} for this incident):")
            sb.AppendLine()
            sb.Append(FormatTiming(owner, now, killGraceMinutes))
            sb.AppendLine()
            If Not String.IsNullOrEmpty(status) Then sb.AppendLine($"Status: {status}")
            If Not String.IsNullOrEmpty(lastError) Then sb.AppendLine($"Last Error: {lastError}")
            sb.AppendLine()
            sb.AppendLine("Possible causes: a process waiting on a resource (database, network share),")
            sb.AppendLine("an executable still running in the background, or a timeout too short for the work.")
            sb.AppendLine()
            sb.AppendLine($"This alert will repeat every {repeatMinutes} minutes until the task ends.")
            Return sb.ToString()
        End Function

    End Module

End Namespace
