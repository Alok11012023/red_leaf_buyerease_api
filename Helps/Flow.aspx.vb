Namespace BuyerEaseBH

    Partial Class Flow
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public strRepID, sC1Win, strAllOption, strSelOption, cmpID As String
        Private dtFlow, dtFinYear As DataTable
        Public strLinkID, strModuleID As String

        Public intDtFormat, intReportMode, intReportAction, intSkipSelSetting, intViewType, intOpenMode As Integer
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
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            FrontObject = New FrontCommon(CommonFxn)

            Me.Title = "Select Flow.."
            cmpID = Session("cmmName")
            sC1Win = Trim(Request("__gsC1Win"))
            
            strModuleID = Trim(Request("ModuleID"))
            strLinkID = Trim(Request("LinkID"))

            LoadData()
            
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub LoadData()
            If Trim(strAllOption) <> "" Then Exit Sub

            Dim qry = "Select ModuleID, LinkID, LinkName, Description, URL " & _
                " From SysNav3 " & _
                " Where ModuleID = '" & strModuleID & "' And LinkID = '" & strLinkID & "' And recEnable = 1" & _
                " Order by [Index]"

            qry &= " Select Top 1 FromDate, ToDate From FinancialYear Where GetDate() Between FromDate And ToDate Order by FromDate Desc "
            Dim ds = CommonFxn.GetData(qry)
            If Not ds Is Nothing Then
                dtFlow = ds.Tables(0)
                dtFinYear = ds.Tables(1)
            End If
        End Sub
        Public Sub DisplayOption()
            Dim intLoop As Integer
            Dim sDate, eDate As String

            If dtFinYear.Rows.Count > 0 Then
                sDate = Format(dtFinYear.Rows(0)("FromDate"), "dd-MMM-yyyy")
                eDate = Format(dtFinYear.Rows(0)("ToDate"), "dd-MMM-yyyy")
            End If

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' align='center' border='0'>")
            Response.Write("<tr class='GroupHead' height='25px' width='99%'>")
            Response.Write("<td colSpan='3'>&nbsp;Report Flow Selection</td>")
            Response.Write("<td align='center' width='1%'>")
            Response.Write("<input style='width: 40px; height: 15px' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputTopButton' tabIndex='3' type='button' value='Exit' />")
            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write("<tr>")
            Response.Write("<td colspan='4' class='BorderLeft BorderBottom'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom questext'>&nbsp;&nbsp;Period&nbsp;")
            Response.Write("</td>")
            Response.Write("<td class='BorderLeft BorderBottom'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtFromDate", "hdFromDate", sDate, , True, False, , , , BuyerEaseBH.FrontCommon.ShowMode.Always, , , , , True, ""))
            Response.Write("</td>")
            Response.Write("<td class='BorderLeft BorderBottom questext'>&nbsp;&nbsp;To&nbsp;")
            Response.Write("</td>")
            Response.Write("<td class='BorderLeft BorderBottom'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtToDate", "hdToDate", eDate, , True, False, , , , BuyerEaseBH.FrontCommon.ShowMode.Always, , , , , True, ""))
            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write("<tr>")
            Response.Write("<td colspan='4' class='BorderLeft BorderBottom'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")


            For intLoop = 0 To dtFlow.Rows.Count - 1
                If dtFlow.Rows.Count < 1 Then Exit For
                Response.Write("<tr>")
                Response.Write("<td class='BorderRight BorderBottom' width='99%' colspan='4'>")
                Response.Write("&nbsp;&nbsp;<a class='AncHomePage' style='color:#333;font-weight:normal;line-height:25px;' href=javascript:PickDate(" & dtFlow.Rows(intLoop)("URL") & ");>" & dtFlow.Rows(intLoop)("LinkName") & "</a>")
                Response.Write("</td>")
                Response.Write("</tr>")
            Next

            Response.Write("</table>")

        End Sub

#Region " Client Side Script"
        Private Sub BuildClientSideScript()

            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register for AJAX v1 -------------------------------
            sbScript.Append("<script language='javascript' src='ajax/common.ashx'></script> " & vbNewLine)
            sbScript.Append("<script language='javascript' src='ajax/BuyerEaseBH.Specialdttohtml,BuyerEaseBH.ashx'></script> " & vbNewLine)
            ' ----- ----------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            '-------- Value Selected ------------------------------------------
            sbScript.Append(" function SelectMe(sSelectedValue) { " & vbNewLine)
            If Trim(sC1Win) <> "" Then
                sbScript.Append("       SetParentWindowValueByID('hdDrillDown_SelectedID','',sSelectedValue);" & vbNewLine)
                sbScript.Append("       SetParentWindowAttributeByID('btnDrillDown_OnSelected','','click','');" & vbNewLine)
            Else
                sbScript.Append("       SetParentValueByID('hdDrillDown_SelectedID','',sSelectedValue);" & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnDrillDown_OnSelected','','click','');" & vbNewLine)
            End If
            sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

                       '----------Page Load-----------------------------------------------
            sbScript.Append(" function jsContentPageLoad() { " & vbNewLine)
            sbScript.Append("   InitJS('Flow', Flow, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "', '" & cmpID & "'); " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------


            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Trim(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
