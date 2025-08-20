Namespace BuyerEaseBH

    Partial Class MoreReportMenu
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public strpRowID, strMoreCritarea, arrCriteria(), arrMoreCriteria, _
        strSetText, strSelectionCriteria, strOptionID As String
        '' Public ds As DataSet, DtHdr, tblShortcuts As DataTable
        Public intDtFormat, intOpenMode As Integer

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
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")
            strpRowID = Request("pRowID")

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            Me.Title = "Report Sub System"
             '' LoadData()
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub Buttgo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles Buttgo.ServerClick
            'LoadData()
        End Sub
        Public Sub DisplayData()
            Dim strValue As String
            strValue = FrontObject.DisplayReportSubSystem(TxtSearch.Value)
            Response.Write(strValue)
        End Sub
        'Private Sub LoadData()
        '    Dim strQry As String

        '    strQry = "Select USR.RepID, USR.pRowID, USR.pRowID As URepID, USR.OptionID, " & _
        '        " USR.recDT, USR.userDtFormat, USR.RepName, USR.ReportString,IsNull(USR.ReportText,'') As ReportText, " & _
        '        " IsNulL(USR.MoreCriteria,'') As MoreCriteria, IsNull(USR.ReportFooter,'') As ReportFooter " & _
        '        " From UserReports USR  " & _
        '        " Where USR.recEnable= 1  " & _
        '        "           And ( Convert(int,Substring(USR.AllUsers," & (CommonFxn.User.ContactType + 1) & ",1)) > 0 " & _
        '        "                       Or USR.pRowID in (Select USD.URepID From UserReportOnDemand USD " & _
        '        "                                               Where USR.pRowID = USD.URepID And USD.ShownType = 1 " & _
        '        "                                               And USD.userID ='" & CommonFxn.User.ID & "') " & _
        '        "               ) "
        '    If Trim(TxtSearch.Value) <> "" Then
        '        strQry &= " and (USR.RepName Like '" & Replace(TxtSearch.Value, "'", "''") & "%') "
        '    End If
        '    strQry &= " Order By RepName"
        '    ds = CommonFxn.GetData(strQry)
        '    tblShortcuts = ds.Tables(0)

        'End Sub
        'Public Sub DisplayData()
        '    If IsNothing(tblShortcuts) Then Exit Sub
        '    If tblShortcuts.Rows.Count < 1 Then Exit Sub

        '    Dim intLoop As Integer
        '    Dim strAnchor As String

        '    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
        '    Response.Write("<tr><td class='silver BorderRightWhite Bold XXSmall' align='left' valign='middle'>&nbsp;Report Name&nbsp;</td></tr>")

        '    For intLoop = 0 To tblShortcuts.Rows.Count - 1
        '        strAnchor = "javascript:openForm(" & Chr(34) & Replace(Replace(Replace(Trim(tblShortcuts.Rows(intLoop).Item("RepID")), " ", "%20"), "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '            & " " & Chr(34) & Replace(Replace(Replace(Trim(tblShortcuts.Rows(intLoop).Item("ReportString")), " ", "%20"), "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '            & " " & Chr(34) & Replace(Replace(Replace(Trim(tblShortcuts.Rows(intLoop).Item("MoreCriteria")), " ", "%20"), "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '            & " " & Chr(34) & Replace(Replace(Replace(Trim(tblShortcuts.Rows(intLoop).Item("ReportText")), " ", "%20"), "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '            & " " & Chr(34) & Replace(Replace(Replace(Trim(tblShortcuts.Rows(intLoop).Item("ReportFooter")), " ", "%20"), "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '            & " " & Chr(34) & Trim(tblShortcuts.Rows(intLoop).Item("URepID")) & Chr(34) & ", " _
        '            & " " & Chr(34) & Trim(tblShortcuts.Rows(intLoop).Item("OptionID")) & Chr(34) & ")"
        '        Response.Write("<tr>")
        '        Response.Write("<td class='BorderLeft BorderRight BorderBottom'>")
        '        Response.Write("<a class='Questions' href='" & strAnchor & "'>&nbsp;" & tblShortcuts.Rows(intLoop).Item("RepName") & " </a>")
        '        Response.Write("&nbsp;</td></tr>")
        '    Next
        '    Response.Write("</table>")
        'End Sub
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
            sbScript.Append(" InitJS('MOREREPORTMENU', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
