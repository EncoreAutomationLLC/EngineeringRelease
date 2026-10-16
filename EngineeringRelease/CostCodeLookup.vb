
Public Class frmCostCodeLookup
    Inherits frmGenericLookup

    Public Sub New(ByVal SearchString As String, _
    ByVal Database As String)

        MyBase.New(SearchString, Database, frmStartupForm.strPassedCompany)

        Dim FormCaption As String = String.Empty

        MyBase.DefaultLinesPerScreen = 20
        MyBase.NoOfKeyFields = 1
        MyBase.SelectDistinct = True
        MyBase.SelectEnabled = True

        SqlFrom = " UsrCostCode "
        'SqlGroupBy = " CostCode, Description, CostCodeType "

        AddLookupField("CostCode", "Cost Code")
        AddLookupField("Description", "Description")
        AddLookupField("CostCodeType", "Type")

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        If FormCaption.Trim <> String.Empty Then Me.Text &= " for " & FormCaption.Trim

    End Sub


End Class