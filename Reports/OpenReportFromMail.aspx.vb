Namespace BuyerEaseBH

    Partial Class OpenReportFromMail
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public strpRowID, strMoreCritarea, arrCriteria(), arrMoreCriteria, strSetText, strSelectionCriteria, strOptionID, strAnchor As String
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
                Session("RedirectURL") = "Reports/OpenReportFromMail.aspx?pRowID=" & strpRowID
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            Me.Title = "Report Sub System"

            LoadReportConfig()
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Public Sub LoadReportConfig()
            Dim intLoop As Integer
            Dim strQry As String
            Dim ds As DataSet

            strQry = "SELECT USR.RepID, USR.pRowID, USR.pRowID As URepID, USR.OptionID, " & _
                    " USR.recDT, USR.userDtFormat, USR.RepName, USR.ReportString,IsNull(USR.ReportText,'') As ReportText, " & _
                    " ISNULL(USR.ReportGroupID,'') As ReportGroupID, ISNULL(gm.MainDescr,'') As ReportGroupName, " & _
                    " IsNulL(USR.MoreCriteria,'') As MoreCriteria, ISNULL(USR.ReportFooter,'') As ReportFooter " & _
                    " FROM UserReports USR  " & _
                    " LEFT JOIN GenMst gm on gm.pGenRowID = USR.ReportGroupID " & _
                    " WHERE USR.recEnable= 1 And USR.pRowID = '" & strpRowID & "' "

            ds = CommonFxn.GetData(strQry)

            If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                lblMsg.Text = "No Data found"
                Return
            End If

            strAnchor = "ReportSubSystem_OpenReport(" & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("RepID")) & Chr(34) & ", " _
                        & " " & Chr(34) & FrontObject.FixURL(Trim(ds.Tables(0).Rows(intLoop).Item("ReportString")), False) & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(ds.Tables(0).Rows(0).Item("MoreCriteria")) & Chr(34) & ", " _
                        & " " & Chr(34) & FrontObject.FixURL(Trim(ds.Tables(0).Rows(0).Item("ReportText")), False) & Chr(34) & ", " _
                        & " " & Chr(34) & FrontObject.FixURL(Trim(ds.Tables(0).Rows(0).Item("ReportFooter")), False) & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(ds.Tables(0).Rows(0).Item("URepID")) & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(ds.Tables(0).Rows(0).Item("OptionID")) & Chr(34) & ");"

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
            sbScript.Append(" InitJS('OPENREPORTFROMMAIL', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            If (Not String.IsNullOrEmpty(strAnchor)) Then
                sbScript.Append(strAnchor)
            End If

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
