Imports System.Collections.Generic
Namespace BuyerEaseBH
    Partial Class AdditionalDashboard
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public strOptionID, strQry, strScreenID, strScreenName As String
        Public intOpenMode As Integer
        Public dtDtl As DataTable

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(AdditionalDashboard))

            'Put user code to initialize the page here
            '==================================================================================================
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strScreenID = Trim(Request("ScreenID"))
            intOpenMode = Val(Request("OpenMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID, True) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            '==================================================================================================

            ' --------------------------------------------------------------
            LoadData()
            If IsNothing(dtDtl) OrElse dtDtl.Rows.Count < 1 OrElse Trim(strScreenName) = "" Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                Exit Sub
            End If
            '' -------------------------------------------------------------- 

            Me.Title = Trim(strScreenName)

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Display List of Screens "
        Private Sub LoadData()

            ' ======== BUILD QUERY ===================================================================================================
            If Trim(strScreenID) <> "" Then
                ' -------- Load Data for A Screen -----------------------------
                strQry = "Select ADC.pRowID, ADC.ScreenID, ISNULL(ADC.ScreenDescr,'') As ScreenDescr, ADC.RowSpan, ADC.ColSpan, " & _
                    "   ADC.Row, ADC.Col, ADC.ColHeight, ADC.RepConfigID, ADC.RefreshTime, USR.RepID, ISNULL(USR.RepName,'') As RepName, " & _
                    "   USR.pRowID As URepID, USR.OptionID, USR.RepName, USR.ReportString, ISNULL(USR.ReportText,'') As ReportText, " & _
                    "   ISNULL(USR.MoreCriteria,'') As MoreCriteria, IsNull(USR.ReportFooter,'') As ReportFooter " & _
                    "   From AddDashboardConfig ADC " & _
                    "   INNER JOIN UserReports USR ON USR.pRowID = ADC.RepConfigID  " & _
                    "   WHERE ScreenID = '" & Trim(strScreenID) & "' AND  ADC.recEnable = 1 AND USR.recEnable= 1 " & _
                    "   Order By Row, Col "
                ' -------------------------------------------------------------
            Else
                ' -------- Load List ------------------------------------------
                strQry = "  SELECT DISTINCT ScreenID, ScreenDescr FROM AddDashboardConfig " & _
                    " WHERE recEnable = 1 Order by ScreenID "
                ' -------------------------------------------------------------
            End If
            ' ========================================================================================================================

            Dataset = CommonFxn.GetData(strQry)
            If IsNothing(Dataset) Then Exit Sub
            If Dataset.Tables.Count < 1 Then Exit Sub
            dtDtl = Dataset.Tables(0)
            If dtDtl.Rows.Count < 1 Then Exit Sub

            ' -------- Initialize Variables -------------------------------
            If Trim(strScreenID) <> "" Then
                strScreenID = Trim(dtDtl.Rows(0).Item("ScreenID"))
                strScreenName = Trim(dtDtl.Rows(0).Item("ScreenDescr"))
            Else : strScreenID = "" : strScreenName = "Additional Dashboard"
            End If
            ' -------------------------------------------------------------
        End Sub

        Public Sub DisplayDashboard()

            ' ----- Display Header -----------------------------------------
            If Trim(strScreenID) = "" Then
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr class='GroupHead' height='24'>")
                Response.Write("<td nowrap align='left'>&nbsp;" & Trim(strScreenName) & "</td>")
                Response.Write("<td nowrap align='right' style='width:1%'>&nbsp;")
                If Trim(strScreenID) <> "" Then
                    Response.Write("<input name='btnbck' id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:jsOpenAdditionalDashboard(" & Chr(34) & Chr(34) & ")' type='button' value='Back' />")
                ElseIf intOpenMode < 1 Then
                    'Response.Write("<input name='btnbck' id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:CloseME()' type='button' value='Exit' />")

                End If
                Response.Write("</td>")
                Response.Write("</td>")
                Response.Write("</table>")
            End If
            ' --------------------------------------------------------------

            ' ----- Display Contents ---------------------------------------
            If Trim(strScreenID) = "" Then
                DisplayDashboardScreenList()
            Else : DisplayDashboardOneScreen()
            End If
            ' --------------------------------------------------------------
        End Sub
#End Region

#Region " Display List of Screens "
        Private Sub DisplayDashboardScreenList()
            If IsNothing(dtDtl) OrElse dtDtl.Rows.Count < 1 Then Exit Sub

            Dim intLoop As Integer

            '' ======= Outer Table ==========================================
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' height='100%' border='0'>")

            For intLoop = 0 To dtDtl.Rows.Count - 1
                Response.Write("<tr>")

                Response.Write("<td nowrap width='10%' align='center' valign='top' class='BorderRightSilver'>&nbsp;</td>")

                Response.Write("<td nowrap width='80%' align='center' valign='top' class='BorderTop Questions12Px'>")
                Response.Write("<a class='AncHomePage' href='javascript:jsOpenAdditionalDashboard(" & Chr(34) & Trim(dtDtl.Rows(intLoop).Item("ScreenID")) & Chr(34) & ")' >")
                Response.Write("" & Trim(dtDtl.Rows(intLoop).Item("ScreenDescr")) & "</a>&nbsp;")
                Response.Write("</td>")

                Response.Write("<td nowrap width='10%' align='center' valign='top' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("</tr>")
            Next
            Response.Write("<td nowrap width='10%' align='center' valign='top' class=''>&nbsp;</td>")
            Response.Write("<td nowrap width='80%' align='center' valign='top' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='top' class=''>&nbsp;</td>")
            Response.Write("</table>")
            '' ========= End - Outer Table ==================================

        End Sub
#End Region

#Region " Display A Screen "
        Private Sub DisplayDashboardOneScreen()
            If IsNothing(dtDtl) OrElse dtDtl.Rows.Count < 1 Then Exit Sub

            Dim intLoop, intRow, intRowSpan, intColSpan, intTotRowSpan As Integer
            Dim strURL, strColHeight As String
            intRow = -1 : intTotRowSpan = 0
            strURL = "" : strColHeight = ""

            '' ======= Outer Table ==========================================
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' height='100%' border='0'>")

            For intLoop = 0 To dtDtl.Rows.Count - 1
                intColSpan = Val(Trim(dtDtl.Rows(intLoop).Item("ColSpan"))) : intRowSpan = Val(Trim(dtDtl.Rows(intLoop).Item("RowSpan")))

                strColHeight = Val(Trim(dtDtl.Rows(intLoop).Item("ColHeight"))) & "px"

                If intRow < Val(Trim(dtDtl.Rows(intLoop).Item("Row"))) Then
                    Response.Write("<tr>")
                    intRow = Val(Trim(dtDtl.Rows(intLoop).Item("Row")))
                End If

                Response.Write("<td nowrap align='center' valign='top' colspan='" & intColSpan & "' rowspan='" & intRowSpan & "'" & _
                             "class='silver Bold XSmall GroupBorderTop GroupBorderRight GroupBorderBottom'>")
                '' ======= Inner Table ==========================================
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                '' ------- Report Heading ---------------------------------------
                Response.Write("<tr class='GroupHead14PX' height='24'>")
                Response.Write("<td nowrap  align='center' valign='middle' width='100%' class='BorderBottomWhite' >")
                Response.Write(FrontObject.FixJSText(Trim(dtDtl.Rows(intLoop).Item("RepName"))) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
                '' --------------------------------------------------------------
                ' --------- Create Frame ---------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap  align='center' valign='top' width='100%' height='" & strColHeight & "'>")
                ' --------- Build URL ------------------------------------------
                strURL = GetReportURL(Trim(dtDtl.Rows(intLoop).Item("RepID")), FrontObject.FixURL(Trim(dtDtl.Rows(intLoop).Item("ReportString")), False), _
                       Trim(dtDtl.Rows(intLoop).Item("MoreCriteria")), _
                       FrontObject.FixURL(Trim(dtDtl.Rows(intLoop).Item("ReportText")), False), _
                       FrontObject.FixURL(Trim(dtDtl.Rows(intLoop).Item("ReportFooter")), False), _
                       Trim(dtDtl.Rows(intLoop).Item("URepID")), _
                       Trim(dtDtl.Rows(intLoop).Item("OptionID")))
                ' -------------------------------------------------------------- 
                ' --------- Frame ----------------------------------------------
                Response.Write("<iframe id='idfram_" & intLoop & "' name='idfram_" & intLoop & "' src='" & strURL & "' style = 'overflow-x: hidden; overflow-y: scroll;' width='100%' height='" & strColHeight & "' frameBorder='no'></iframe>")
                ' --------------------------------------------------------------
                Response.Write("</td>")
                Response.Write("</tr>")
                '' --------------------------------------------------------------
                Response.Write("</table>")
                '' ========= End - Inner Table ==================================
                Response.Write("</td>")
                If intLoop = dtDtl.Rows.Count - 1 OrElse Val(Trim(dtDtl.Rows(intLoop + 1).Item("Row"))) > intRow Then Response.Write("</tr>")

                ' --------- Set Refresh Interval of Frame ----------------------
                SetRefreshTime(intLoop, "idfram_" & intLoop, Val(Trim(dtDtl.Rows(intLoop).Item("RefreshTime"))), intTotRowSpan, intRowSpan)
                ' --------------------------------------------------------------
            Next
            Response.Write("</table>")
            '' ========= End - Outer Table ==================================

        End Sub
        Private Function GetReportURL(ByVal repID As String, ByVal RpString As String, ByVal RpMore As String, ByVal RpstrText As String, ByVal RpstrFullTextRight As String, ByVal RowID As String, ByVal OptID As String) As String
            If Trim(repID) = "" Then Return ""

            Dim iRepSel As Integer = IIf(CommonFxn.User.UserPreferences.Item("ReportSelection") > 0, 1, 0)
            Dim sURL As String = ""

            If InStr("--MIS071--MIS072--ASSOCIATEPROFILE--", "--" & Trim(repID) & "--") > 0 Then
                Return "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportViewer.aspx?rptType=" & repID & "&OptionID=" & OptID & "&ParamInfo=" & RpString & "&MoreCriteria=" & RpMore & "&SetText=" & FrontObject.FixJSText(RpstrText) & "&FullSetText=" & FrontObject.FixJSText(RpstrFullTextRight) & "&URepID=" & RowID
            ElseIf InStr("----MIS044--MIS054--MIS054PO--MIS055--MIS070--MIS074--MIS076--MIS077--MIS081--MIS083--MIS084--MIS084A--MIS084B--MIS084C--MIS084D--MIS084E--MIS085--MIS217ITEM--MIS172--" & _
                         "MIS088--MIS089--MIS219--MIS219N--MIS220--MIS230--MIS016--MIS017--MIS018--MIS018N--MIS020--MIS022--MIS021--MIS061--MIS062--MISItemMst--MISASS0--MIS092--MIS022C--" & _
                         "MIS023C--MIS085--STK078--STK080--STK081--Ven011--", "--" & Trim(repID) & "--") > 0 Then
                sURL = "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "" & IIf((iRepSel > 0), "/Helps/SelectionCriteria.aspx", "/Reports/Specialdttohtml.aspx")
                Return sURL & "?ParamInfo=" & repID & "&OptionID=" & OptID & "&setDefValue=" & RpString & "&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=" & RpMore & "&SetText=" & FrontObject.FixJSText(RpstrText) & "&FullSetText=" & FrontObject.FixJSText(RpstrFullTextRight) & "&URepID=" & RowID & "&ViewType=1"
            ElseIf InStr("--PM001--", "--" & Trim(repID) & "--") > 0 Then
                'Return  "../PMTracker/PMTrackerList.aspx?ParamInfo=" & strRepID & "&OptionID=" & strOptionID & "&CommunityID=" & strCommunityID & "&setDefValue="&strParamString&"&SetText="&strText&"&FullSetText="&strFullTextRight&"&SearchID=&SearchText=<%=strSearchText%>&MoreCriteria=<%=strMoreCriteria%>&NavSearch=&EntryMode=2";
            Else
                sURL = "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "" & IIf((iRepSel > 0), " & ""/Helps/SelectionCriteria.aspx", "/Reports/DtToHtml.aspx")
                Return sURL & "?ParamInfo=" & repID & "&OptionID=" & OptID & "&setDefValue=" & RpString & "&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=" & RpMore & "&SetText=" & FrontObject.FixJSText(RpstrText) & "&FullSetText=" & FrontObject.FixJSText(RpstrFullTextRight) & "&URepID=" & RowID & "&ViewType=1"
            End If
            Return ""
        End Function
        Public Sub SetRefreshTime(ByVal intLoop As Integer, ByVal strFrameID As String, ByVal intRefreshTime As Integer, ByVal intTotRowSpan As Integer, ByVal intRowSpan As Integer) '' intRefreshTime (In Minutes)
            Dim sbScript As String = ""
            ''sbScript = "adjustFrameHeight(" & Chr(34) & strFrameID & Chr(34) & ", " & intTotRowSpan & ", " & intRowSpan & ");" & vbNewLine
            sbScript &= "window.setInterval('reloadIFrame(" & Chr(34) & strFrameID & Chr(34) & ");', " & intRefreshTime * 60000 & ");" & vbNewLine '' Converting intRefreshTime into Millisecond by * 60000
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "JSReloadTime_" & intLoop, sbScript, True)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.AdditionalDashboard,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('ADDITIONALDASHBOARD', AdditionalDashboard, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Open Additional Dashboard ---------------------------------------
            sbScript.Append("function jsOpenAdditionalDashboard(sScreenID) {" & vbNewLine)
            sbScript.Append("   OpenFormParamEx(jRootPath + '/AdditionalDashboard.aspx', 'OptionID=" & Trim(strOptionID) & "&ScreenID='+ sScreenID, '', '', 1);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------  

            ' ---- Reload IFrame ---------------------------------------------------
            sbScript.Append("function reloadIFrame(sFrameID) {" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sFrameID, 'iFrame', 'src', GetAttributeByID(sFrameID, 'iFrame', 'src'));" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------  

            ' ---- Adjust Frame Height ---------------------------------------------
            sbScript.Append("function adjustFrameHeight(sFrameID, iTotRowSpan, iRowSpan) {" & vbNewLine)
            sbScript.Append("   var iWinHeight = window.innerHeight;" & vbNewLine)
            sbScript.Append("   GetObjectByID(sFrameID).style.height = (iWinHeight / iTotRowSpan) * iRowSpan + 'px';" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append("   //alert(window.innerHeight);" & vbNewLine)
            sbScript.Append(" " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
