Namespace BuyerEaseBH

    Partial Class ComplianceLeft
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public ds As DataSet

        Public strOptionID, strpRowID As String
        Public intOpenMode As Integer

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")
            strpRowID = Trim(Request("pRowID"))

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            LoadRight()
            Me.Title = "Compliance Setup"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub LoadRight()
            If Trim(strpRowID) <> "" Then Exit Sub

            Dim strQry As String
            strQry = " Select Top 1 pRowID From ComplianceHeader " & _
                " Where ParentID is null Order By SeqNo "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                strpRowID = ds.Tables(0).Rows(0).Item("pRowID")
            End If
        End Sub

        Public Sub DisplayTree(Optional ByVal strTreeParentid As String = "", Optional ByVal intDepth As Integer = 0)
            Dim strQry As String
            Dim intLoop As Integer
            Dim dtTree As DataTable

            intDepth += 1

            strQry = " Select pRowID, Descr, ISNULL(ParentID,'') as ParentID " & _
                " from ComplianceHeader " & _
                " Where ParentID " & IIf(Trim(strTreeParentid) = "", "is null", "= '" & Trim(strTreeParentid) & "'") & " " & _
                " Order By SeqNo "
            ds = CommonFxn.GetData(strQry)
            dtTree = ds.Tables(0)

            For intLoop = 0 To dtTree.Rows.Count - 1
                Response.Write("<tr><td nowrap valign='Top'>" & Replace(Space(4 * intDepth), " ", "&nbsp;"))
                Response.Write("<a name='tag1' class='AncHomePage' href='javascript:NodeClicked(" & Chr(34) & dtTree.Rows(intLoop).Item("pRowID") & Chr(34) & ", " & Chr(34) & dtTree.Rows(intLoop).Item("ParentID") & Chr(34) & ")'>&nbsp;" & dtTree.Rows(intLoop).Item("Descr") & "&nbsp;</a>")
                Response.Write("<input type='hidden' id='hdRowID' name='hdRowID' value='" & dtTree.Rows(intLoop).Item("pRowID") & "'>")
                Response.Write("</td></tr>")
                DisplayTree(dtTree.Rows(intLoop).Item("pRowID"), intDepth)
            Next
        End Sub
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
            sbScript.Append(" InitJS('COMPLIANCELEFT', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
