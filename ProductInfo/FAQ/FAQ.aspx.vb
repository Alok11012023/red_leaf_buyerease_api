Namespace BuyerEaseBH

    Partial Class FAQ
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public Dataset As New DataSet

        Public strOptionID, strpRowID As String

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = Trim(Dataset.Tables(0).Rows(0).Item("FAQGroup"))
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadData() As Boolean
            Dim strSql As String
            strSql = "Select grp.MainDescr as FAQGroup, FAQ.MainDescr as FAQQuestion, FAQ.chrVal1 as FAQAnswer " & _
                " From GenMst FAQ " & _
                " Inner Join GenMst grp on grp.GenID = '090' And grp.pGenRowID = FAQ.chrVal3 And grp.recEnable = 1 " & _
                " Where FAQ.GenID = '095' And FAQ.recEnable = 1 " & _
                "       And FAQ.pGenRowID = '" & strpRowID & "' "
            Dataset = CommonFxn.GetData(strSql)

            Return Dataset.Tables(0).Rows.Count > 0
        End Function
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('FAQ', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
