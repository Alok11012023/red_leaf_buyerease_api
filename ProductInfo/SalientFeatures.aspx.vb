Namespace BuyerEaseBH

    Partial Class SalientFeatures
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon


        Public Dataset As New DataSet
        Public dtDtl As New DataTable

        Public strOptionID, strPageName As String
        Public intOpenMode, intPageType As Integer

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
            FrontObject = New FrontCommon(CommonFxn)

            strOptionID = Request("OptionID")
            intOpenMode = Val(Request("OpenMode"))
            intPageType = Val(Request("PageType"))

            If intPageType <> 43 Then intPageType = 44
            strPageName = IIf(intPageType = 43, "Technical Features", "Salient Features")
            LoadSysData()
            Me.Title = "strPageName"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Sub LoadSysData()
            Dim strSql As String

            strSql = "Select MainDescr As FAQGroup, SubDescr As FAQQuestion, ''  as FAQAnswer, " & _
                " '' As ImageName, '' As ImageExtn, '' As FileIcon " & _
                " From SysData22  where GenID = '84' And MainID = '" & intPageType & "' " & _
                " Order by numVal1, MainID, SubID "

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)
        End Sub
#End Region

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
            sbScript.Append(" InitJS('SALIENTFEATURES', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
