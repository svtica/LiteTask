' -----------------------------------------------------------------------------
' LiteTask - part of LiteSuite. Released under The Unlicense (see LICENSE).
' File:    SqlObjectNameTests.vb
' Author:  LiteTask contributors
' Date:    2026-11-30
' Purpose: Unit tests for LiteTask.SqlObjectName: the object list of the SQL tab
'          hides the default dbo schema, keeps any other schema, sorts on the
'          name shown, and generated queries keep the qualified name.
' -----------------------------------------------------------------------------
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports LiteTask.LiteTask

<TestClass>
Public Class SqlObjectNameTests

    <TestMethod>
    Public Sub DboSchema_IsHiddenByDefault()
        Dim o As New SqlObjectName("dbo", "Customers", showDefaultSchema:=False)
        Assert.AreEqual("Customers", o.DisplayName)
        Assert.AreEqual("Customers", o.ToString())
        Assert.AreEqual("[dbo].[Customers]", o.QualifiedName)
    End Sub

    <TestMethod>
    Public Sub DboSchema_IgnoresCase()
        Dim o As New SqlObjectName("DBO", "Customers", showDefaultSchema:=False)
        Assert.AreEqual("Customers", o.DisplayName)
        Assert.AreEqual("[DBO].[Customers]", o.QualifiedName)
    End Sub

    <TestMethod>
    Public Sub DboSchema_ShownWhenOptionIsOn()
        Dim o As New SqlObjectName("dbo", "Customers", showDefaultSchema:=True)
        Assert.AreEqual("dbo.Customers", o.DisplayName)
        Assert.AreEqual("[dbo].[Customers]", o.QualifiedName)
    End Sub

    <TestMethod>
    Public Sub OtherSchema_IsAlwaysShown()
        Dim o As New SqlObjectName("audit", "Journal", showDefaultSchema:=False)
        Assert.AreEqual("audit.Journal", o.DisplayName)
        Assert.AreEqual("[audit].[Journal]", o.QualifiedName)
    End Sub

    <TestMethod>
    Public Sub SameNameInTwoSchemas_StaysDistinct()
        Dim a As New SqlObjectName("dbo", "Journal", showDefaultSchema:=False)
        Dim b As New SqlObjectName("audit", "Journal", showDefaultSchema:=False)
        Assert.AreNotEqual(a.DisplayName, b.DisplayName)
        Assert.AreNotEqual(a.QualifiedName, b.QualifiedName)
    End Sub

    <TestMethod>
    Public Sub QualifiedName_QuotesLikeQuoteName()
        Dim o As New SqlObjectName("dbo", "Odd]Name", showDefaultSchema:=False)
        Assert.AreEqual("Odd]Name", o.DisplayName)
        Assert.AreEqual("[dbo].[Odd]]Name]", o.QualifiedName)
    End Sub

    <TestMethod>
    Public Sub Sort_UsesTheNameShown()
        Dim items = {
            New SqlObjectName("dbo", "Zones", False),
            New SqlObjectName("audit", "Journal", False),
            New SqlObjectName("dbo", "Accounts", False),
            New SqlObjectName("dbo", "Journal", False)
        }
        Dim sorted = SqlObjectName.SortByDisplayName(items).Select(Function(o) o.DisplayName).ToArray()
        CollectionAssert.AreEqual({"Accounts", "audit.Journal", "Journal", "Zones"}, sorted)
    End Sub

End Class
