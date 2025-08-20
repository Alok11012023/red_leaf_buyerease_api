Namespace BuyerEaseBH

    Partial Class CommentViewer
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public Dataset As New DataSet
        Public FrontObject As FrontCommon

        Public strOptionID, strCommunityID, strContextID, strContextString, strpRowID, strContextType As String
        Public intContextType As Integer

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
            strpRowID = Trim(Request("pRowID"))
            strCommunityID = Trim(Request("CommunityID"))
            strContextID = Trim(Request("ContextID"))
            strContextType = Val(Request("ContextType"))
            'strContextString = Replace(Trim(Request("ContextString")), "'", "&#39;")
            strContextString = FrontObject.FixURL(Trim(Request("ContextString")))

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)

            Me.Title = "Comment(s)" & IIf(Trim(strContextString) = "", "", " for " & Replace(Trim(strContextString), "'", "&#39;"))

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadData() As Boolean
            Dim strSql As String

            If Trim(strContextID) = "" Then Return False

            strSql = " Select um.UserName, cl.recUser, Min(cl.recDt) as ViewedOn " & _
                " From CommentLog cl " & _
                " Inner Join Comment cm on cm.pRowID = cl.CommentHdrID " & _
                "           And cm.ContextID = '" & strContextID & "' " & _
                "           And cm.ContextType=" & strContextType & " " & _
                " Inner Join UserMaster um on um.pUserID = cl.recUser " & _
                " Where cl.CommentHdrID = '" & strpRowID & "' " & _
                " Group by um.UserName, cl.recUser " & _
                " Order by ViewedOn Desc "
            Dataset = CommonFxn.GetData(strSql)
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
            sbScript.Append(" InitJS('COMMENTVIEWER', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
