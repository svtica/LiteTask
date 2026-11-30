' -----------------------------------------------------------------------------
' LiteTask - part of LiteSuite. Released under The Unlicense (see LICENSE).
' File:    ActionOrderTests.vb
' Author:  LiteTask contributors
' Date:    2026-11-30
' Purpose: Unit tests for LiteTask.ActionOrder: moving an action up or down
'          really changes the order, removing one renumbers the others, and
'          a list not sorted by Order is handled by object, not by position.
' -----------------------------------------------------------------------------
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports LiteTask.LiteTask

<TestClass>
Public Class ActionOrderTests

    Private Shared Function Actions(ParamArray names As String()) As List(Of TaskAction)
        Return names.Select(Function(n, i) New TaskAction With {.Name = n, .Order = i + 1}).ToList()
    End Function

    Private Shared Function Names(actions As List(Of TaskAction)) As String()
        Return actions.OrderBy(Function(a) a.Order).Select(Function(a) a.Name).ToArray()
    End Function

    <TestMethod>
    Public Sub MoveDown_SwapsWithTheNextAction()
        Dim list = Actions("A", "B", "C")
        Assert.IsTrue(ActionOrder.Move(list, list(0), 1))
        CollectionAssert.AreEqual({"B", "A", "C"}, Names(list))
        CollectionAssert.AreEqual({1, 2, 3}, list.Select(Function(a) a.Order).ToArray())
    End Sub

    <TestMethod>
    Public Sub MoveUp_SwapsWithThePreviousAction()
        Dim list = Actions("A", "B", "C")
        Assert.IsTrue(ActionOrder.Move(list, list(2), -1))
        CollectionAssert.AreEqual({"A", "C", "B"}, Names(list))
    End Sub

    <TestMethod>
    Public Sub Move_AtEitherEnd_DoesNothing()
        Dim list = Actions("A", "B")
        Assert.IsFalse(ActionOrder.Move(list, list(0), -1))
        Assert.IsFalse(ActionOrder.Move(list, list(1), 1))
        CollectionAssert.AreEqual({"A", "B"}, Names(list))
    End Sub

    <TestMethod>
    Public Sub Move_ListNotSortedByOrder_MovesTheGivenAction()
        ' Stored order differs from list position (as after a reload)
        Dim c = New TaskAction With {.Name = "C", .Order = 3}
        Dim a = New TaskAction With {.Name = "A", .Order = 1}
        Dim b = New TaskAction With {.Name = "B", .Order = 2}
        Dim list As New List(Of TaskAction) From {c, a, b}
        Assert.IsTrue(ActionOrder.Move(list, a, 1))
        CollectionAssert.AreEqual({"B", "A", "C"}, Names(list))
    End Sub

    <TestMethod>
    Public Sub Remove_RenumbersTheOthers()
        Dim list = Actions("A", "B", "C")
        Assert.IsTrue(ActionOrder.Remove(list, list(1)))
        CollectionAssert.AreEqual({"A", "C"}, Names(list))
        CollectionAssert.AreEqual({1, 2}, list.Select(Function(x) x.Order).ToArray())
    End Sub

    <TestMethod>
    Public Sub Normalize_FillsGapsAndKeepsTiesInListOrder()
        Dim list As New List(Of TaskAction) From {
            New TaskAction With {.Name = "X", .Order = 5},
            New TaskAction With {.Name = "Y", .Order = 2},
            New TaskAction With {.Name = "Z", .Order = 5}
        }
        ActionOrder.Normalize(list)
        CollectionAssert.AreEqual({"Y", "X", "Z"}, list.Select(Function(x) x.Name).ToArray())
        CollectionAssert.AreEqual({1, 2, 3}, list.Select(Function(x) x.Order).ToArray())
    End Sub

    <TestMethod>
    Public Sub NextOrder_FollowsTheHighestOrder()
        Assert.AreEqual(1, ActionOrder.NextOrder(New List(Of TaskAction)()))
        Dim list As New List(Of TaskAction) From {New TaskAction With {.Order = 4}, New TaskAction With {.Order = 2}}
        Assert.AreEqual(5, ActionOrder.NextOrder(list))
    End Sub

End Class
