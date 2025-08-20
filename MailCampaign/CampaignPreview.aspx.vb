Namespace BuyerEaseBH

    Partial Class CampaignPreview
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public strOptionID, strCampaignID, strCampaignTitle, strCampaignSubject, strCampaignBody As String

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

            strOptionID = Trim(Request("OptionID"))
            strCampaignID = Trim(Request("pRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            strCampaignTitle = "" : strCampaignSubject = "" : strCampaignBody = ""
            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = "Campaign: " & Trim(strCampaignTitle) & " - " & Trim(strCampaignSubject)
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadData() As Boolean
            Dim strSql As String
            Dim Dataset As DataSet

            ' ==== Get Campaign Details ============================================
            strSql = "Select cl.pRowID, cl.CampaignTitle, cl.Subject,  cl.CampaignBody, cl.CampaignType, " & _
                " cl.recUser, ISNULL(um.UserName,'') as recUserName, cl.recDt, " & _
                " cl.recAddUser, ISNULL(umAdd.UserName,'') as recAddUserName, cl.recAddDt " & _
                " From CampaignList cl " & _
                " Left Join UserMaster um on um.pUserID = cl.recUser " & _
                " Left Join UserMaster umAdd on umAdd.pUserID = cl.recAddUser " & _
                " Where cl.pRowID = '" & strCampaignID & "' "
            Dataset = CommonFxn.GetData(strSql)
            If Dataset.Tables(0).Rows.Count < 1 Then Return False
            ' ======================================================================
            strCampaignTitle = Dataset.Tables(0).Rows(0).Item("CampaignTitle")
            strCampaignSubject = Dataset.Tables(0).Rows(0).Item("Subject")
            strCampaignBody = Dataset.Tables(0).Rows(0).Item("CampaignBody")

            Return True
        End Function

#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('CAMPAIGNPREVIEW', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
