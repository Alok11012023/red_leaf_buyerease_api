Imports System
Imports System.Collections.Generic
Imports System.Web
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports System.Web.UI.HtmlControls
Imports System.Web.Services
Imports System.Web.Script.Services
Imports System.Data
Imports System.Collections
Imports System.Collections.ArrayList
Imports System.Array

Namespace BuyerEaseBH

    Partial Class DashBoardCalendar
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public iDisplayMode, intDtFormat As Integer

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
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(DashBoardCalendar))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            intDtFormat = 2 'IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            If (Not Page.IsPostBack) Then
                iDisplayMode = Val(Request("DisplayMode"))
                hdHeight.Value = "300"
                hdWidth.Value = "500"
                hdEnable.Value = "True"
                hdCurrentDate.Value = CommonFxn.DateCheck.DateToString(DateTime.Now, intDtFormat)
                hdSelectedValue.Value = hdDisplayDate.Value = hdCurrentDate.Value
                hdBaseURL.Value = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)
                hdMode.Value = iDisplayMode
                hdConfigParam.Value = "0\aDue|Red||ActivityStatus=6&DateType=62\aDone|Green||ActivityStatus=10&DateType=4"
                hdSPName.Value = ""
                hdSPParam.Value = ""
                spnMain.InnerHtml = BuildCalender()
            End If
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Protected Sub LoadData()

        End Sub
#End Region

#Region "Build Calendar"
        Private Function BuildCalender() As String
            '========= Declare Variables =========================================================
            Dim iMode As Integer, iRowCount As Integer, iColCount As Integer = 7, iSubColCount As Integer = 0, iRow As Integer, _
             iCol As Integer
            Dim sVal As String, sClass As String, sAttribute As String, sAttribute2 As String, sFilter As String, sHtmlSource_Row2 As String
            Dim bPrint As Boolean
            Dim dTotalDue As Double = 0, dVal As Double, dVal2 As Double
            Dim dtCurrent As DateTime, dtStartDate As DateTime, dtEndDate As DateTime, dtDate As DateTime
            Dim sHeight, sWidth, sEnable, sCurrentDate, sSPName, sSPParam, sBaseURL As String
            Dim _dataSet As DataSet
            Dim _dt As DataTable
            Dim _ConfigParam As New Dictionary(Of String, String)
            Dim sbHtmlSource As New System.Text.StringBuilder("")
            Dim CommonFxn As CommonLayer.Common
            Dim FrontObject As FrontCommon

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            '=====================================================================================

            ' ==== Initialize Variables ==========================================================
            sHeight = hdHeight.Value : sWidth = hdWidth.Value : sEnable = hdEnable.Value : sCurrentDate = hdCurrentDate.Value
            sSPName = hdSPName.Value : sSPParam = hdSPParam.Value : sBaseURL = hdBaseURL.Value

            iMode = Convert.ToInt32(hdMode.Value)
            _ConfigParam = String2Dictionary(hdConfigParam.Value)

            iColCount = IIf((iMode > 0), 4, 7)
            iSubColCount = _ConfigParam.Keys.Count
            ' ---- Build Period ------------------------------------------
            Try
                dtCurrent = Convert.ToDateTime(sCurrentDate)
            Catch
                dtCurrent = DateTime.Now
            End Try
            If iMode > 0 Then
                ' Year View
                If dtCurrent.Month < 4 Then
                    dtStartDate = dtCurrent.AddMonths(0 - 8 - dtCurrent.Month).AddDays(1 - dtCurrent.Day)
                Else
                    dtStartDate = dtCurrent.AddMonths(4 - dtCurrent.Month).AddDays(1 - dtCurrent.Day)
                End If
                dtEndDate = dtStartDate.AddYears(1).AddDays(-1)
            Else
                ' Month View
                dtStartDate = dtCurrent.AddDays(1 - dtCurrent.Day)
                dtEndDate = dtStartDate.AddMonths(1).AddDays(-1)
            End If
            ' ------------------------------------------------------------

            ' ---- Varidate Variables ------------------------------------
            If _ConfigParam Is Nothing OrElse _ConfigParam.Keys.Count < 1 Then
                Return "Incorrect Configuration String"
            End If
            ' ------------------------------------------------------------
            ' ====================================================================================

            ' ========= Load Data ================================================================

            ' _dataSet = CalenderObj.LoadDataForCalender(sSPName, sSPParam, iMode, dtStartDate.ToString("dd-MMM-yyyy"), dtEndDate.ToString("dd-MMM-yyyy"))
            _dataSet = CommonFxn.GetData(" EXEC TEST_CAL ")
            If _dataSet Is Nothing OrElse _dataSet.Tables.Count < 3 Then
                Return "Error"
            End If
            _dt = _dataSet.Tables(0)

            sbHtmlSource.Append("<table border='2' cellspacing='0' cellpadding='1' style='min-height:" + sHeight + "px;min-width:" + sWidth + "px;max-height:" + sHeight + "px;max-width:" + sWidth + "px; ' class='BorderLeftSilver BorderRightSilver BorderBottomSilver BorderTopSilver'>")
            sbHtmlSource.Append("<tr><td width='100%' align='center' valign='top'>")
            sbHtmlSource.Append("<table border='0' cellspacing='0' cellpadding='2' width='100%'>")
            ' ---- Format Header -----------------------------------------
            sbHtmlSource.Append("<tr height='30px'>")
            ' Back Button
            sbHtmlSource.Append("<td nowrap width='5%' colspan='" + iSubColCount.ToString() + "' align='center' valign='middle' class=''>")
            sbHtmlSource.Append("&nbsp;<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Images/back.gif' style='cursor:pointer' onclick='AddMonth(" & IIf((iMode > 0), "-12", "-1") & ")' /></td>")

            ' Gap
            'sbHtmlSource.Append("<td nowrap width='40%' class='FourPX BorderLeft'>&nbsp;</td>");

            ' Current Displayed Period Caption
            If iMode > 0 Then
                sVal = dtStartDate.ToString("yyyy") + "-" + dtEndDate.ToString("yyyy")
                sClass = "Bold"
                sAttribute = ""
            Else
                sVal = dtStartDate.ToString("MMMM yyyy")
                sClass = "questions bold"
                sAttribute = "onclick='javascript:ChangeMode(1)'"
            End If
            sbHtmlSource.Append("<td nowrap width='10%' colspan='" + (iSubColCount + 2).ToString() + "' align='center' valign='middle' " + " " + sAttribute + " class='" + sClass + " BorderLeft BorderRight'>" + " " + "<br class='FourPX' />" + sVal + "<br class='FourPX' />" + "<br class='FourPX' />" + "</td>")

            ' Gap
            'sbHtmlSource.Append("<td nowrap width='40%' class='FourPX BorderRight'>&nbsp;</td>");

            ' Next Button
            sbHtmlSource.Append("<td nowrap width='5%' colspan='" + iSubColCount.ToString() + "' align='center' valign='middle' class=''>")
            sbHtmlSource.Append("&nbsp;<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Images/next.gif' style='cursor:pointer'  onclick='AddMonth(" & IIf((iMode > 0), "12", "1") & ")' /></td>")

            sbHtmlSource.Append("</tr>")
            ' ------------------------------------------------------------

            ' ---- Show Summaries ----------------------------------------
            sbHtmlSource.Append("<tr height='12px'>")

            ' Back Button
            sAttribute = sBaseURL + "&StartDate=&EndDate=" + dtStartDate.AddDays(-1).ToString("dd-MMM-yyyy") + ""
            sbHtmlSource.Append(BuildCalendarCell(_dataSet.Tables(1), _ConfigParam, "", sAttribute, sAttribute, 0, _
             dVal))

            ' Gap
            sAttribute = ""
            sbHtmlSource.Append("<td nowrap width='40%' rowspan='2' class='FourPX BorderLeft'>&nbsp;</td>")

            ' Current Displayed Period Caption
            sAttribute = sBaseURL + "&StartDate=" + dtStartDate.ToString("dd-MMM-yyyy") + "&EndDate=" + dtEndDate.ToString("dd-MMM-yyyy") + ""
            sAttribute2 = sBaseURL + "&StartDate=&EndDate=" + dtEndDate.ToString("dd-MMM-yyyy") + ""
            sbHtmlSource.Append(BuildCalendarCell(_dataSet.Tables(0), _ConfigParam, "", sAttribute, sAttribute2, dVal, _
             dVal2))

            ' Gap
            sbHtmlSource.Append("<td nowrap width='40%' rowspan='2' class='FourPX BorderRight'>&nbsp;</td>")

            ' Next Button
            dTotalDue = 0
            If Not IsDBNull(_dataSet.Tables(1).Compute("SUM(WorkCount)", "recType = 0 And WorkCount > 0")) Then
                dTotalDue = Convert.ToDouble(_dataSet.Tables(1).Compute("SUM(WorkCount)", "recType = 0 And WorkCount > 0"))
            End If
            If Not IsDBNull(_dataSet.Tables(0).Compute("SUM(WorkCount)", "recType = 0 And WorkCount > 0")) Then
                dTotalDue += Convert.ToDouble(_dataSet.Tables(0).Compute("SUM(WorkCount)", "recType = 0 And WorkCount > 0"))
            End If

            sAttribute = sBaseURL + "&StartDate=" + dtEndDate.AddDays(1).ToString("dd-MMM-yyyy") + "&EndDate="
            sbHtmlSource.Append(BuildCalendarCell(_dataSet.Tables(2), _ConfigParam, "", sAttribute, sAttribute, dVal2, _
             dVal2))

            sbHtmlSource.Append("</tr>")
            ' ------------------------------------------------------------
            sbHtmlSource.Append("</td></tr></table>")


            '========= Build Calendar=============================================================
            sbHtmlSource.Append("<tr><td width='100%' align='center' valign='top' class=''>")
            sbHtmlSource.Append("<table border='0' cellspacing='0' cellpadding='1' width='100%'>")

            ' ---- Format Days -------------------------------------------
            If iMode < 1 Then
                sbHtmlSource.Append("<tr height='24px'>")
                sbHtmlSource.Append("<td nowrap colspan='" + (iSubColCount).ToString() + "' align='center' valign='middle' class='BorderTop silver ElevenPX Bold'>Sun</td>")
                sbHtmlSource.Append("<td nowrap colspan='" + (iSubColCount).ToString() + "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Mon</td>")
                sbHtmlSource.Append("<td nowrap colspan='" + (iSubColCount).ToString() + "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Tue</td>")
                sbHtmlSource.Append("<td nowrap colspan='" + (iSubColCount).ToString() + "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Wed</td>")
                sbHtmlSource.Append("<td nowrap colspan='" + (iSubColCount).ToString() + "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Thu</td>")
                sbHtmlSource.Append("<td nowrap colspan='" + (iSubColCount).ToString() + "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Fri</td>")
                sbHtmlSource.Append("<td nowrap colspan='" + (iSubColCount).ToString() + "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Sat</td>")
                sbHtmlSource.Append("</tr>")
            End If
            ' ------------------------------------------------------------

            ' ---- Initialize Variables ----------------------------------
            If iMode > 0 Then
                iRowCount = 3
                dtDate = dtStartDate
            Else
                iRowCount = Math.Truncate((dtEndDate.Day + CInt(dtStartDate.DayOfWeek)) / 7)
                If ((dtEndDate.Day + CInt(dtStartDate.DayOfWeek)) Mod 7) > 0 Then iRowCount += 1
                dtDate = dtStartDate.AddDays(0 - CInt(dtStartDate.DayOfWeek))
            End If


            ' ---- Build Calendar ----------------------------------------
            For iRow = 0 To iRowCount - 1
                sbHtmlSource.Append("<tr height='" + ((Convert.ToDouble(sHeight) - 50) / iRowCount).ToString() + "px'>")
                sHtmlSource_Row2 = ""
                For iCol = 0 To iColCount - 1
                    bPrint = (dtDate >= dtStartDate AndAlso dtDate <= dtEndDate)
                    sVal = IIf((iMode > 0), dtDate.ToString("MMM"), dtDate.Day.ToString())

                    sAttribute = ""
                    sClass = "BorderTop Bold"
                    If iCol > 0 Then
                        sClass += " BorderLeft"
                    End If
                    If iMode > 0 AndAlso bPrint Then
                        sAttribute = "onclick = ChooseMonth('" + dtDate.ToString("dd-MMM-yyyy") + "')"
                    End If
                    sbHtmlSource.Append("<td nowrap colspan='" + (iSubColCount).ToString() + "' align='center' valign='middle' " & IIf(bPrint, "", "rowspan='2'") & " " & sAttribute & " class='" & sClass & "'>")
                    sbHtmlSource.Append(" " & IIf(bPrint AndAlso Not String.IsNullOrEmpty(sVal), "<br class='ElevenPX' />" & sVal & "<br class='ElevenPX' />" & "<br class='ElevenPX' />", "&nbsp;" & " </td>"))


                    If bPrint Then
                        If iMode > 0 Then
                            sAttribute = sBaseURL + "&StartDate=" + dtDate.ToString("dd-MMM-yyyy") + "&EndDate=" + dtDate.AddMonths(1).AddDays(-1).ToString("dd-MMM-yyyy") + ""
                            sAttribute2 = sBaseURL + "&StartDate=&EndDate=" + dtDate.AddMonths(1).AddDays(-1).ToString("dd-MMM-yyyy") + ""
                            sFilter = "AND DtPart = '" + dtDate.ToString("MMM-yyyy") + "'"
                        Else
                            sAttribute = sBaseURL + "&StartDate=" + dtDate.ToString("dd-MMM-yyyy") + "&EndDate=" + dtDate.ToString("dd-MMM-yyyy") + ""
                            sAttribute2 = sBaseURL + "&StartDate=&EndDate=" + dtDate.ToString("dd-MMM-yyyy") + ""
                            sFilter = " AND DtPart = '" + dtDate.ToString("dd-MMM-yyyy") + "'"
                        End If
                        sHtmlSource_Row2 += BuildCalendarCell(_dataSet.Tables(0), _ConfigParam, sFilter, sAttribute, sAttribute2, dVal, _
                         dVal)
                    End If

                    dtDate = IIf((iMode > 0), dtDate.AddMonths(1), dtDate.AddDays(1))
                Next
                sbHtmlSource.Append("</tr>")
                If Not String.IsNullOrEmpty(sHtmlSource_Row2) Then
                    sbHtmlSource.Append("<tr height='12px'>")
                    sbHtmlSource.Append(sHtmlSource_Row2)
                    sbHtmlSource.Append("</tr>")
                End If
            Next
            ' ------------------------------------------------------------

            sbHtmlSource.Append("</td></tr></table>")
            sbHtmlSource.Append("</table>")
            Return sbHtmlSource.ToString()
        End Function
        Private Function BuildCalendarCell(dt As DataTable, _ConfigParam As Dictionary(Of String, String), sFilter As String, sDrillURL As String, sDrillURL1 As String, dPCount As Double, _
         dCount As Double) As String
            dCount = dPCount
            Dim sHtmlSource As String = "", sClass As String, sAttribute As String
            Dim sConfig As String()
            Dim jLoop As Integer = 0
            Dim dVal As Double

            For Each kvp As KeyValuePair(Of String, String) In _ConfigParam
                sConfig = kvp.Value.Split("|")
                dVal = 0
                sAttribute = ""
                If dt IsNot Nothing Then
                    If Not IsDBNull(dt.Compute("SUM(WorkCount)", "recType = " + kvp.Key + " And WorkCount > 0 " + sFilter)) Then
                        dVal = Convert.ToDouble(dt.Compute("SUM(WorkCount)", "recType = " + kvp.Key + " And WorkCount > 0 " + sFilter))
                    End If
                End If

                If Convert.ToDouble(kvp.Key) = 0 Then
                    dCount += dVal
                    dVal = dCount
                    sAttribute = sDrillURL1
                Else
                    sAttribute = sDrillURL
                End If

                sClass = "questions"
                If jLoop = 0 AndAlso Not String.IsNullOrEmpty(sFilter) Then
                    sClass += " BorderLeft"
                End If
                If dVal > 0 Then
                    If sConfig.Length > 3 AndAlso Not String.IsNullOrEmpty(sConfig(3)) Then
                        sAttribute += "&" + sConfig(3)
                    End If
                    sAttribute = "onclick=""javascript:Navigate2URL('" + sAttribute + "', 1)"""
                End If
                sHtmlSource += "<td nowrap align='center' valign='middle' " + sAttribute + " class='" + sClass + "' title='" + sConfig(0) + "'>"
                sHtmlSource += "" + IIf(dt Is Nothing, sConfig(0), IIf(dVal > 0, dVal.ToString("##,##0"), "-"))
                sHtmlSource += "</td>"
                jLoop += 1
            Next
            Return sHtmlSource
        End Function
#Region "Dictionary"
        Public Function String2Dictionary(sString As String) As Dictionary(Of String, String)
            Dim aDict As New Dictionary(Of String, String)()
            If String.IsNullOrEmpty(sString) Then
                Return aDict
            End If

            Dim arrStr As String() = sString.Split(Convert.ToChar(27))
            For i As Integer = 0 To arrStr.Length - 1
                Dim arrStr1 As String() = arrStr(i).Split("\a")
                If arrStr1.Length > 1 AndAlso arrStr1(1).Trim() <> "" Then
                    aDict.Add(arrStr1(0).Trim(), arrStr1(1).Trim())
                End If
            Next
            Return aDict
        End Function
#End Region
        Public Function LoadDataForCalender(spName As String, strSPParam As String, Mode As Integer, sStartDate As String, sEndDate As String) As DataSet
            Dim ds As DataSet
            ds = CommonFxn.GetData(" EXEC TEST_CAL ")
            Return ds

            'Dim spParam As Dictionary(Of String, ArrayList)
            'spParam = String2ALDictionary(strSPParam)
            'spParam = SetDictionaryValue(spParam, "Mode", Mode.ToString())

            'If Not String.IsNullOrEmpty(sStartDate) Then
            '    spParam = SetDictionaryValue(spParam, "StartDate", sStartDate)
            'End If
            'If Not String.IsNullOrEmpty(sEndDate) Then
            '    spParam = SetDictionaryValue(spParam, "EndDate", sEndDate)
            'End If

        End Function
        Private Sub BtnReload_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnReload.ServerClick
            Dim dtSome As DateTime
            Try
                dtSome = hdCurrentDate.Value
            Catch ex As Exception
                dtSome = DateTime.Now
            End Try
            hdCurrentDate.Value = CommonFxn.DateCheck.DateToString(dtSome.AddMonths(Val(hdAddValue.Value)), intDtFormat)
            spnMain.InnerHtml = BuildCalender()
        End Sub
#End Region

#Region " Build Client-side Script "
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.DashBoardCalendar,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("DateFunctionsJSScript", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/DateFunctions.js")
            ' ----------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("<script language='javascript' type='text/javascript'>" & vbNewLine)
            sbScript.Append(" function pload(){ " & vbNewLine)
            sbScript.Append("  InitJS('DashBoardCalendar', DashBoardCalendar, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)
            sbScript.Append(" } ")
            ' ----------------------------------------------------------------------

            ' ---- Change Month to Year View ---------------------------------------
            sbScript.Append("function ChangeMode(NewMode){" & vbNewLine)
            sbScript.Append(" var cModeObj = document.getElementById('" + hdMode.ClientID + "');" & vbNewLine)
            sbScript.Append(" cModeObj.value = NewMode;" & vbNewLine)
            sbScript.Append(" document.getElementById('" + btnReload.ClientID + "').click();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Add Month -------------------------------------------------------
            sbScript.Append("function AddMonth(MthNo){" & vbNewLine)
            sbScript.Append(" document.getElementById('" + hdAddValue.ClientID + "').value = MthNo;" & vbNewLine)
            sbScript.Append(" document.getElementById('" + btnReload.ClientID + "').click();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Select Month Or Year --------------------------------------------
            sbScript.Append("function ChooseMonth(ChoosenMonth){" & vbNewLine)
            sbScript.Append("  var cDateObj = document.getElementById('" + hdCurrentDate.ClientID + "');" & vbNewLine)
            sbScript.Append("  var cModeObj = document.getElementById('" + hdMode.ClientID + "');" & vbNewLine)
            sbScript.Append("  cDateObj.value = ChoosenMonth;" & vbNewLine)
            sbScript.Append("  cModeObj.value = 0;" & vbNewLine)
            sbScript.Append(" document.getElementById('" + hdAddValue.ClientID + "').value = 0;" & vbNewLine)
            sbScript.Append(" document.getElementById('" + btnReload.ClientID + "').click();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace