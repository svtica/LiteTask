' -----------------------------------------------------------------------------
' LiteTask - part of LiteSuite. Released under The Unlicense (see LICENSE).
' File:    SqlObjectName.vb
' Author:  LiteTask contributors
' Date:    2026-11-30
' Purpose: Table or view listed in the object list of the SQL tab. The list
'          shows a short name (the default "dbo" schema is hidden unless the
'          SqlConfiguration/ShowDboSchema option is on), while the generated
'          query always uses the fully qualified, quoted name
'          ([schema].[name]). Any other schema stays visible so two tables
'          with the same name in different schemas cannot be confused.
' -----------------------------------------------------------------------------
Namespace LiteTask

    Public NotInheritable Class SqlObjectName

        Public Const DefaultSchema As String = "dbo"

        Public ReadOnly Property Schema As String
        Public ReadOnly Property Name As String
        ''' Name shown in the list
        Public ReadOnly Property DisplayName As String
        ''' Quoted schema-qualified name used in generated queries: [schema].[name]
        Public ReadOnly Property QualifiedName As String

        Public Sub New(schema As String, name As String, showDefaultSchema As Boolean)
            Me.Schema = If(schema, "")
            Me.Name = If(name, "")
            DisplayName = FormatDisplayName(Me.Schema, Me.Name, showDefaultSchema)
            QualifiedName = QuoteName(Me.Schema) & "." & QuoteName(Me.Name)
        End Sub

        ''' Short name for the list: "Table" for the dbo schema (unless asked to
        ''' show it), "schema.Table" for any other schema.
        Public Shared Function FormatDisplayName(schema As String, name As String, showDefaultSchema As Boolean) As String
            If String.IsNullOrEmpty(schema) Then Return name
            If Not showDefaultSchema AndAlso String.Equals(schema, DefaultSchema, StringComparison.OrdinalIgnoreCase) Then
                Return name
            End If
            Return schema & "." & name
        End Function

        ''' Same result as T-SQL QUOTENAME: brackets, with "]" doubled.
        Public Shared Function QuoteName(identifier As String) As String
            Return "[" & If(identifier, "").Replace("]", "]]") & "]"
        End Function

        ''' Sorts the list on the name the user sees.
        Public Shared Function SortByDisplayName(items As IEnumerable(Of SqlObjectName)) As List(Of SqlObjectName)
            Return items.OrderBy(Function(o) o.DisplayName, StringComparer.CurrentCultureIgnoreCase) _
                        .ThenBy(Function(o) o.QualifiedName, StringComparer.Ordinal) _
                        .ToList()
        End Function

        ''' The combo box shows ToString()
        Public Overrides Function ToString() As String
            Return DisplayName
        End Function

    End Class

End Namespace
