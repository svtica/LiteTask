' -----------------------------------------------------------------------------
' LiteTask - part of LiteSuite. Released under The Unlicense (see LICENSE).
' File:    LockHolderPolicyTests.vb
' Author:  LiteTask contributors
' Date:    2026-11-30
' Purpose: Unit tests for LiteTask.LockHolderPolicy and LiteTask.TaskLockOwner:
'          a skipped trigger behind a long but healthy run (owner alive, within
'          its timeout) is not an incident; a run past its timeout, an ended
'          owner or an unknown holder is. The alert gives the running time, the
'          configured timeout and what happens when it is reached.
' -----------------------------------------------------------------------------
Imports System.IO
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports LiteTask.LiteTask

<TestClass>
Public Class LockHolderPolicyTests

    Private Shared ReadOnly Reference As New DateTime(2026, 1, 15, 2, 0, 0)

    Private Shared Function Owner(runStart As DateTime, timeoutMinutes As Integer) As TaskLockOwner
        Return New TaskLockOwner With {
            .TaskName = "Tâche-Exemple",
            .ProcessId = 4242,
            .ProcessStartTime = runStart.AddHours(-3),
            .RunStartTime = runStart,
            .TimeoutMinutes = timeoutMinutes
        }
    End Function

    <TestMethod>
    Public Sub LongRunWithinTimeout_IsNotAnIncident()
        ' Catch-up run of 20 minutes, 60-minute timeout
        Dim o = Owner(Reference, 60)
        Assert.AreEqual(LockHolderState.LongRunning, LockHolderPolicy.Classify(o, True, Reference.AddMinutes(20)))
    End Sub

    <TestMethod>
    Public Sub RunPastItsTimeout_IsOverdue()
        Dim o = Owner(Reference, 60)
        Assert.AreEqual(LockHolderState.Overdue, LockHolderPolicy.Classify(o, True, Reference.AddMinutes(61)))
    End Sub

    <TestMethod>
    Public Sub RunAtExactlyItsTimeout_IsStillLongRunning()
        Dim o = Owner(Reference, 60)
        Assert.AreEqual(LockHolderState.LongRunning, LockHolderPolicy.Classify(o, True, Reference.AddMinutes(60)))
    End Sub

    <TestMethod>
    Public Sub EndedOwner_IsOwnerGone()
        Dim o = Owner(Reference, 60)
        Assert.AreEqual(LockHolderState.OwnerGone, LockHolderPolicy.Classify(o, False, Reference.AddMinutes(5)))
    End Sub

    <TestMethod>
    Public Sub NoRecord_IsUnknown()
        Assert.AreEqual(LockHolderState.Unknown, LockHolderPolicy.Classify(Nothing, False, Reference))
    End Sub

    <TestMethod>
    Public Sub EffectiveTimeout_IsTheSumOfTheActions_WithDefaultForUnset()
        Dim actions As New List(Of TaskAction) From {
            New TaskAction With {.TimeoutMinutes = 30},
            New TaskAction With {.TimeoutMinutes = 0}
        }
        Assert.AreEqual(90.0, LockHolderPolicy.EffectiveTimeout(actions).TotalMinutes)
        Assert.AreEqual(60.0, LockHolderPolicy.EffectiveTimeout(Nothing).TotalMinutes)
    End Sub

    <TestMethod>
    Public Sub OverdueAlert_GivesRunningTimeTimeoutAndWhatHappens()
        Dim o = Owner(Reference, 60)
        Dim now = Reference.AddMinutes(65)
        Dim subject = LockHolderPolicy.BlockedAlertSubject("Tâche-Exemple", 1, LockHolderState.Overdue, o, 12, now)
        StringAssert.Contains(subject, "Overdue")
        StringAssert.Contains(subject, "running 65 min")
        StringAssert.Contains(subject, "timeout 60 min")

        Dim body = LockHolderPolicy.BlockedAlertBody("Tâche-Exemple", 1, LockHolderState.Overdue, o,
                                                     Reference.AddMinutes(1), 12, now, 60, 10)
        StringAssert.Contains(body, "Running For: 65 minutes")
        StringAssert.Contains(body, "Configured Timeout: 60 minutes")
        StringAssert.Contains(body, "Timeout Reached At: 2026-01-15 03:00:00")
        StringAssert.Contains(body, "Forced Recovery At: 2026-01-15 03:10:00")
        StringAssert.Contains(body, "kills the processes of the task")
        Assert.IsFalse(body.Contains("hung"), "the alert must not claim the run is hung")
    End Sub

    <TestMethod>
    Public Sub UnknownHolderAlert_DoesNotClaimTheRunIsHung()
        Dim body = LockHolderPolicy.BlockedAlertBody("Tâche-Exemple", 2, LockHolderState.Unknown, Nothing,
                                                     Reference, 40, Reference.AddMinutes(20), 60, 10)
        StringAssert.Contains(body, "could not be identified")
        Assert.IsFalse(body.Contains("hung"))
        StringAssert.Contains(LockHolderPolicy.BlockedAlertSubject("Tâche-Exemple", 2, LockHolderState.Unknown, Nothing, 40, Reference), "Task Blocked")
    End Sub

    <TestMethod>
    Public Sub OverdueRunAlert_GivesTimeoutInsteadOfAFixedThreshold()
        Dim o = Owner(Reference, 90)
        Dim body = LockHolderPolicy.OverdueRunAlertBody("Tâche-Exemple", 1, o, "Running", Nothing,
                                                        Reference.AddMinutes(95), 60, 10)
        StringAssert.Contains(body, "Configured Timeout: 90 minutes")
        StringAssert.Contains(body, "Running For: 95 minutes")
        StringAssert.Contains(LockHolderPolicy.OverdueRunAlertSubject("Tâche-Exemple", 1, o, Reference.AddMinutes(95)), "timeout 90 min")
    End Sub

    ' --- TaskLockOwner ---

    <TestMethod>
    Public Sub Owner_RoundTripsThroughItsText()
        Dim o = Owner(Reference, 45)
        Dim back = TaskLockOwner.Parse(o.Serialize())
        Assert.IsNotNull(back)
        Assert.AreEqual(o.TaskName, back.TaskName)
        Assert.AreEqual(o.ProcessId, back.ProcessId)
        Assert.AreEqual(o.ProcessStartTime, back.ProcessStartTime)
        Assert.AreEqual(o.RunStartTime, back.RunStartTime)
        Assert.AreEqual(45, back.TimeoutMinutes)
        Assert.AreEqual(Reference.AddMinutes(45), back.Deadline)
    End Sub

    <TestMethod>
    Public Sub Owner_IncompleteTextIsIgnored()
        Assert.IsNull(TaskLockOwner.Parse(""))
        Assert.IsNull(TaskLockOwner.Parse("TaskName=Tâche-Exemple" & vbCrLf & "ProcessId=abc"))
    End Sub

    <TestMethod>
    Public Sub Owner_WriteReadDelete_OnlyByTheOwningProcess()
        Dim dir = Path.Combine(Path.GetTempPath(), "LiteTaskLockTests_" & Guid.NewGuid().ToString("N"))
        Try
            Dim o = Owner(Reference, 30)
            o.TaskName = "Tâche:Exemple/1"
            TaskLockOwner.Write(dir, o)
            Assert.IsNotNull(TaskLockOwner.Read(dir, "Tâche:Exemple/1"))
            Assert.IsNull(TaskLockOwner.Read(dir, "Autre-Tâche"))

            TaskLockOwner.Delete(dir, "Tâche:Exemple/1", o.ProcessId + 1)
            Assert.IsNotNull(TaskLockOwner.Read(dir, "Tâche:Exemple/1"), "another process must not remove the record")

            TaskLockOwner.Delete(dir, "Tâche:Exemple/1", o.ProcessId)
            Assert.IsNull(TaskLockOwner.Read(dir, "Tâche:Exemple/1"))
        Finally
            If Directory.Exists(dir) Then Directory.Delete(dir, True)
        End Try
    End Sub

    <TestMethod>
    Public Sub Owner_CurrentProcessIsAlive_ReusedIdIsNot()
        Dim current = TaskLockOwner.ForCurrentProcess("Tâche-Exemple", DateTime.Now, 60)
        Assert.IsTrue(current.IsProcessAlive())

        ' Same id, different process start time: the id was reused by another program
        Dim reused = TaskLockOwner.ForCurrentProcess("Tâche-Exemple", DateTime.Now, 60)
        reused.ProcessStartTime = reused.ProcessStartTime.AddHours(-5)
        Assert.IsFalse(reused.IsProcessAlive())
    End Sub

End Class
