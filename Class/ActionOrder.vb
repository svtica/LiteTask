' -----------------------------------------------------------------------------
' LiteTask - part of LiteSuite. Released under The Unlicense (see LICENSE).
' File:    ActionOrder.vb
' Author:  LiteTask contributors
' Date:    2026-11-30
' Purpose: Order of the actions of a task, as edited in the task form. Kept out
'          of TaskForm so it can be unit-tested.
'
'          Before: the task form moved an action in the list, then renumbered
'          the actions by their previous Order (so a move had no effect), and
'          rebuilt the data-bound grid row by row (which throws on a bound
'          grid). Delete and edit used the grid row index as an index in the
'          action list, which differ when the list is not sorted by Order.
'          Now: the actions are identified by object, the list is kept sorted
'          by Order, and Order is renumbered 1..n after each change.
' -----------------------------------------------------------------------------
Namespace LiteTask

    Public Module ActionOrder

        ''' Sorts the list by Order (stable) and renumbers it 1..n
        Public Sub Normalize(actions As List(Of TaskAction))
            If actions Is Nothing Then Return
            Dim sorted = actions.Select(Function(a, i) New With {.Action = a, .Position = i}) _
                                .OrderBy(Function(x) x.Action.Order) _
                                .ThenBy(Function(x) x.Position) _
                                .Select(Function(x) x.Action) _
                                .ToList()
            actions.Clear()
            actions.AddRange(sorted)
            For i = 0 To actions.Count - 1
                actions(i).Order = i + 1
            Next
        End Sub

        ''' Moves an action up (offset -1) or down (+1). Returns False at either end.
        Public Function Move(actions As List(Of TaskAction), action As TaskAction, offset As Integer) As Boolean
            Normalize(actions)
            Dim index = actions.IndexOf(action)
            Dim target = index + offset
            If index < 0 OrElse target < 0 OrElse target >= actions.Count Then Return False
            actions.RemoveAt(index)
            actions.Insert(target, action)
            For i = 0 To actions.Count - 1
                actions(i).Order = i + 1
            Next
            Return True
        End Function

        Public Function Remove(actions As List(Of TaskAction), action As TaskAction) As Boolean
            If actions Is Nothing OrElse Not actions.Remove(action) Then Return False
            Normalize(actions)
            Return True
        End Function

        ''' Order for a new action added at the end
        Public Function NextOrder(actions As List(Of TaskAction)) As Integer
            If actions Is Nothing OrElse actions.Count = 0 Then Return 1
            Return actions.Max(Function(a) a.Order) + 1
        End Function

    End Module

End Namespace
