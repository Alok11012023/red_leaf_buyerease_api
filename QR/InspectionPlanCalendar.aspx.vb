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

    Partial Class InspectionPlanCalendar
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public intLoop, intModule, intSysType As Integer

        Public strOptionID, sQry As String
        Public strActivityCriteria, arrParamString(), arrParamText() As String
        Public strParamString, strParamText, strReportFooter, strRepID As String
        Dim _ConfigParam As New Dictionary(Of String, String)
        Public ds As DataSet
        Public dtActivityCombo As DataTable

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
            Ajax.Utility.RegisterTypeForAjax(GetType(InspectionPlanCalendar))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intModule = Val(Request("ModuleType"))                                              '0 For Quality Module; 1 For PO Module; 2 For Sampling Module

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intSysType = IIf(intModule > 0, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014"), 0, 2), 1)        '0~All Activity|1~Only Sys|2~Only Other

            ' --  Selection Criteria ------------------------------------
            strRepID = IIf(intModule > 0, IIf(intModule > 1, "Plan2", "Plan1"), "Plan0")
            strParamString = FrontObject.FixURL(FrontObject.LoadUserSelection(strRepID, strParamText))
            strParamText = FrontObject.FixURL(strParamText)
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 25 Then ReDim Preserve arrParamString(24)
            arrParamText = strParamText.Split("|")
            If arrParamText.Length < 20 Then ReDim Preserve arrParamText(19)
            strParamString = "" : strParamText = ""
            '----------------------------------------------------------------

            ' ----- Page Load -----------------------------------------------            
            If (Not Page.IsPostBack) Then
                FillCboActivity()
                hdCurrentDate.Value = CommonFxn.DateCheck.DateToString(DateTime.Now)
                hdAddValue.Value = 0
                hdMode.Value = Val(Request("DisplayMode"))
            End If
            '----------------------------------------------------------------

            '----- Title & Caption ------------------------------------------
            Me.Title = IIf(intModule > 0, IIf(intModule > 1, "Sampling", "Customer PO"), "Quality") & " - Inspection Plan"
            ltlFormCaption.Text = Me.Title
            '---------------------------------------------------------------
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub FillCboActivity()
            ' -- Load Collection List ---------------------------------------- 
            sQry = " SELECT gdAct.pGenRowID As ActivityID, gdAct.MainDescr As ActivityDescr" & _
                " FROM GenMst gdAct " & _
                " WHERE gdAct.GenID = '" & IIf(intModule > 1, "047", "045") & "' "

            If intSysType > 0 Then
                sQry &= IIf(intSysType = 1, " AND", " AND NOT") & " gdAct.LocID  = 'SYS' "
            End If

            sQry &= " ORDER BY ActivityID "

            ds = CommonFxn.GetData(sQry)
 
            If Not IsNothing(ds) AndAlso ds.Tables(0).Rows.Count > 0 Then dtActivityCombo = ds.Tables(0)
            ' ----------------------------------------------------------------             
        End Sub
#End Region

#Region " Display "
        Public Sub DisplaySelectionCriteria()
            Dim iCount, intActivityCount As Integer
            Dim strFields, strAnchor, arr(), arrRow() As String

            '   0 For Quality Module;   1 For PO Module;    2 For Sampling Module

            strFields = "Customer~230~CustomerID^81|Vendor~232~VendorID^82|Vendor Zone~15~ZoneID^88" & _
                "|Season~203~SeasonID^97|" & _
                "|Product Category~204~ProdCateID^89" & _
                "|Product Sub Category~200~ProdSubCateID^90" & _
                "|Product~205~ProdID^91" & _
                "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~973~ThemeID^" & IIf(intModule > 1, "100", "112") & _
                "|Age Group~977~AgeGroupID^|" & _
                "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~247~DivisonID^92" & _
                "|M R~248~MRID^93"
            If (intModule < 2) Then strFields &= "|Q R~249~QRID^94"
            strFields &= "|Inspector~349~InspectorID^"

            arr = strFields.Split("|")
            Response.Write("<table width='100%' border='0' cellpadding='2'>")

            ' == Selection Criteria ============================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' align ='left' valign='middle' class='questext2 Bold ElevenPX'>&nbsp;Selection Criteria&nbsp;</td>")
            Response.Write("<td nowrap width='98%' colspan='3' align ='left' valign='middle' class='questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            iCount = 0
            For intLoop = 0 To arr.Length - 1
                arrRow = arr(intLoop).Split("~")
                If (arrRow.Length < 3 OrElse Trim(arr(0)) = "") Then
                    Response.Write("  <tr><td width='100%' colspan='4' class='BorderBottom'>&nbsp;</td></tr>")
                    Continue For
                End If

                strAnchor = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                            & " true, " & Chr(34) & "img_HelpIcon_" & iCount & Chr(34) & ", " & Chr(34) & "img_UndoIcon_" & iCount & Chr(34) & ", ##SHOW##)"

                Response.Write("<tr onmouseover='" & Replace(strAnchor, "##SHOW##", "true") & "' onmouseout='" & Replace(strAnchor, "##SHOW##", "false") & "'>")
                strAnchor = "javascript:jsOpenHelp('" & Trim(arrRow(1)) & "','txtFieldDescr_" & iCount & "','hdFieldID_" & iCount & "', '', '', -1, 1);"
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='questext2'>")
                Response.Write("<a class='AncHomePage'  href=" & Chr(34) & strAnchor & Chr(34) & ">&nbsp;" & Trim(arrRow(0)) & "&nbsp;</a>")
                Response.Write("<input type='hidden' id='hdFieldID_" & iCount & "' name ='hdFieldID_" & iCount & "' value='" & Trim(arrParamString(5 + iCount)) & "' />")
                Response.Write("<input type='hidden' id='hdFieldParam_" & iCount & "' name ='hdFieldParam_" & iCount & "' value='" & Trim(arrRow(2)) & "' />")
                Response.Write("</td>")
                Response.Write("<td nowrap width='97%' align='left' valign='middle' class=''>")
                Response.Write("<input type='text' id='txtFieldDescr_" & iCount & "' name='txtFieldDescr_" & iCount & "' readonly " _
                                    & " value='" & Replace(Trim(arrParamText(iCount)), "'", "&#39;") & "' class='InputTextBottom questext2' style='width:100%' />")
                Response.Write("</td>")

                ' Help Icon
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class=''>")
                Response.Write("<img id='img_HelpIcon_" & iCount & "' style='cursor: pointer;visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & ";' " _
                    & " src='../sysImages/help.gif' alt='Select " & Replace(Trim(arrRow(0)), "'", "&#39;") & "' onclick=" & Chr(34) & strAnchor & Chr(34) & " />&nbsp;")
                Response.Write("</td>")

                ' Reset Button
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class=''>")
                Response.Write("<img id='img_UndoIcon_" & iCount & "' style='cursor: pointer;visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & ";' " _
                    & " src='../sysImages/undo.gif' alt='Reset " & Replace(Trim(arrRow(0)), "'", "&#39;") & "' onclick='javascript:ResetSelection(" & iCount & ")' />&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
                iCount += 1
            Next

          
            ' Activity
            intActivityCount = 0
            If Not IsNothing(dtActivityCombo) AndAlso dtActivityCombo.Rows.Count > 0 Then
                strFields = Trim(arrParamString(2))
                Response.Write("<tr>")
                Response.Write("<td colspan='4' nowrap align='center' valign='top' class='GroupBorderTop'>")
                Response.Write("<div style='height:110px;overflow-x:hidden;overflow-y:auto;'>")
                Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing ='0'>")
                'Header
                Response.Write("<tr class='silver'>")
                Response.Write("<td align='center' valign='middle' class='BorderTopSilver BorderLeftSilver BorderRightSilver'>&nbsp;</td>")
                Response.Write("<td align='center' valign='middle' class='BorderTopSilver BorderRightSilver questext2 Bold'>")
                Response.Write(" NAME (Select Activity Upto 3.) ")
                Response.Write("</td>")
                Response.Write("</tr>")

                For intLoop = 0 To dtActivityCombo.Rows.Count - 1
                    Response.Write("<tr>")
                    Response.Write("<td align='right' valign='middle' class='" & IIf(intLoop = 0, "BorderTopSilver", "BorderTop") & " BorderLeftSilver BorderRight' style='width:5%'>")
                    Response.Write("<input type='checkbox' id='chkActivity_Include_" & intLoop & "' name='chkActivity_Include_" & intLoop & "' value='1' " & _
                                    " onclick=" & Chr(34) & "jsActivityCombo_check(this)" & Chr(34) & _
                                    "  " & IIf(strFields.IndexOf(Trim(dtActivityCombo.Rows(intLoop).Item("ActivityID"))) >= 0, " checked ", "") & "  />")
                    Response.Write("<input type='hidden' id='hdActivityID_" & intLoop & "' name='hdActivityID_" & intLoop & "' value='" & Trim(dtActivityCombo.Rows(intLoop).Item("ActivityID")) & "' />")
                    Response.Write("</td>")

                    Response.Write("<td align='left' valign='middle' class='" & IIf(intLoop = 0, "BorderTopSilver", "BorderTop") & " BorderRightSilver' style='width:95%'>")
                    Response.Write("<input type='text' id='txtActivityDs_" & intLoop & "' name='txtActivityDs_" & intLoop & "' class='InputNoBorder questext2' " & _
                            " value='" + Trim(dtActivityCombo.Rows(intLoop).Item("ActivityDescr")) + "' style='width: 90px; background-color: transparent;' />")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    If strFields.IndexOf(Trim(dtActivityCombo.Rows(intLoop).Item("ActivityID"))) >= 0 Then intActivityCount += 1
                Next
                Response.Write("<tr><td colspan ='2' class='BorderTopSilver' style='width:100%'>&nbsp;</td></tr>")
                Response.Write("</table>")
                Response.Write("</div>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            ' Length & Activity Config
            Response.Write("<tr>")
            Response.Write("<td colspan='4' nowrap align='center' >&nbsp;")
            Response.Write("<input type='hidden' id='hdSelectionFields_Length' name ='hdSelectionFields_Length' value='" & iCount & "' />")
            Response.Write("<input type='hidden' id='hdSelectedActivity_Count' name ='hdSelectedActivity_Count' value='" & intActivityCount & "' />")
            Response.Write("<input type='hidden' id='hdActivityFields_Length' name ='hdActivityFields_Length' " & _
                                " value='" & IIf(Not IsNothing(dtActivityCombo), dtActivityCombo.Rows.Count, 0) & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            'Activity Criteria List
            strAnchor = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                   & " true, " & Chr(34) & "img_ActivityCriteriaList_AddActivityHelpIcon" & Chr(34) & ", " & Chr(34) & Chr(34) & ", ##SHOW##)"
            Response.Write("<tr onmouseover='" & Replace(strAnchor, "##SHOW##", "true") & "' onmouseout='" & Replace(strAnchor, "##SHOW##", "false") & "'>")
            Response.Write("<td colspan='4' nowrap align='center' valign='top' class='GroupBorderTop'>")
            Response.Write("<table id='ActivityCriteriaList_Table' name='ActivityCriteriaList_Table' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("<input type='button' name='btnActivityCriteriaList_AddRow' id='btnActivityCriteriaList_AddRow' onclick='ActivityCriteriaList_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdActivityCriteriaList_AddRowDs' id='hdActivityCriteriaList_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdActivityCriteriaList_AddRowID' id='hdActivityCriteriaList_AddRowID' />")
            Response.Write("<input type='hidden' name='hdActivityCriteriaList_Save' id='hdActivityCriteriaList_Save' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            ' ==================================================================================
        End Sub
#End Region

#Region "Build Calendar"
        Private Function BuildCalender() As String
            '========= Declare Variables =========================================================
            Dim iMode, iRowCount, iColCount, iSubColCount, iRow, iCol As Integer
            Dim sVal, sClass, sHeight, sWidth, sAttribute, sFilter, sHtmlSource_Row2, sHoliday, sBaseURL, sSubURLIDs, arrVal(), arrIDs(), arrDs() As String
            Dim bPrint As Boolean
            Dim dTotalDue As Double
            Dim dtStartDate, dtEndDate, dtDate, dtTempDate As DateTime
            Dim _dataSet As DataSet
            Dim _dr() As DataRow
            Dim sbHtmlSource As New System.Text.StringBuilder("")
            '=====================================================================================

            ' ==== Initialize Variables ==========================================================
            dTotalDue = 0 : iColCount = 7 : iSubColCount = 0

            sHeight = "300" : sWidth = "500"
            iMode = Convert.ToInt32(hdMode.Value)

            If Trim(Request("hdActivityConfig")) = "" Then Return "Incorrect Configuration String"
            arrVal = Trim(Request("hdActivityConfig")).Split("^")

            If (arrVal.Length < 2 OrElse Trim(arrVal(0)) = "" OrElse Trim(arrVal(1)) = "") Then Return "Incorrect Configuration String"
            arrIDs = arrVal(0).Split("~") : arrDs = arrVal(1).Split("~")
            If (arrIDs.Length <> arrDs.Length) Then Return "Incorrect Configuration String"
            sVal = ""
            For iRow = 0 To arrIDs.Length - 1
                If (Trim(arrIDs(iRow)) = "" OrElse Trim(arrDs(iRow)) = "") Then Continue For
                sVal &= IIf(Trim(sVal) <> "", Chr(27), "") & Trim(arrIDs(iRow)) & Chr(29) & Trim(arrDs(iRow)) & "|" & IIf(iRow > 0, IIf(iRow > 1, "bg26", "bg21"), "bg3")
            Next
            _ConfigParam = FrontObject.String2Dictionary(sVal)

            ' ---- Varidate Variables ------------------------------------
            If IsNothing(_ConfigParam) OrElse _ConfigParam.Keys.Count < 1 Then
                Return "Incorrect Configuration String"
            End If
            ' ------------------------------------------------------------

            iColCount = IIf((iMode > 0), 4, 8)
            iSubColCount = _ConfigParam.Keys.Count
            sBaseURL = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/DtToHTML.aspx?ParamInfo=" & IIf(intModule > 1, "016", "217") & "&OptionID=" & strOptionID & "&CommunityID=&setDefValue="
            ' ---- Build Period ------------------------------------------
            Try
                dtTempDate = Convert.ToDateTime(hdCurrentDate.Value)
            Catch
                dtTempDate = DateTime.Now
            End Try
            dtTempDate = dtTempDate.AddMonths(Val(hdAddValue.Value))
            hdCurrentDate.Value = CommonFxn.DateCheck.DateToString(dtTempDate)

            If iMode > 0 Then
                ' Year View
                If dtTempDate.Month < 4 Then
                    dtStartDate = dtTempDate.AddMonths(0 - 8 - dtTempDate.Month).AddDays(1 - dtTempDate.Day)
                Else
                    dtStartDate = dtTempDate.AddMonths(4 - dtTempDate.Month).AddDays(1 - dtTempDate.Day)
                End If
                dtEndDate = dtStartDate.AddYears(1).AddDays(-1)
            Else
                ' Month View
                dtStartDate = dtTempDate.AddDays(1 - dtTempDate.Day)
                dtEndDate = dtStartDate.AddMonths(1).AddDays(-1)
            End If
            ' ------------------------------------------------------------

            ' ====================================================================================

            ' ========= Load Data ================================================================
            sSubURLIDs = "0^" & IIf(intModule > 1, "016", "217")
            _dataSet = Load_CalenderData(dtStartDate, dtEndDate, sSubURLIDs)
            If _dataSet Is Nothing OrElse _dataSet.Tables.Count < 4 Then
                Return "Error"
            End If
            strParamString = GetParamString2Drill(sSubURLIDs, strParamText)
            '----------------------------------------------------------------
            ' ====================================================================================
            sbHtmlSource.Append("<table border='2' cellspacing='0' cellpadding='1' " & _
                                " style='min-height:" & sHeight & "px;min-width:" & sWidth & "px;max-height:" & sHeight & "px;max-width:" & sWidth & "px; ' " & _
                                " class='BorderLeftSilver BorderRightSilver BorderBottomSilver BorderTopSilver'>")
            sbHtmlSource.Append("<tr><td width='100%' align='center' valign='top'>")
            sbHtmlSource.Append("<table border='0' cellspacing='0' cellpadding='2' width='100%'>")

            ' ---- Format Header ---------------------------------------------
            sbHtmlSource.Append("<tr height='30px'>")
            ' Back Button
            sbHtmlSource.Append("<td nowrap width='5%' colspan='" & iSubColCount & "' align='center' valign='middle' >")
            sbHtmlSource.Append("&nbsp;<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Images/back.gif' style='cursor:pointer' onclick='AddMonth(" & IIf((iMode > 0), "-12", "-1") & ")' />&nbsp;&nbsp;&nbsp;</td>")

            ' Gap
            sbHtmlSource.Append("<td nowrap width='40%' class='BorderLeft'>&nbsp;&nbsp;&nbsp;</td>")

            ' Current Displayed Period Caption
            sClass = "AncHomePage Bold"
            If iMode > 0 Then
                sVal = dtStartDate.ToString("yyyy") & "-" & dtEndDate.ToString("yyyy")
                sAttribute = ""
            Else
                sVal = dtStartDate.ToString("MMMM yyyy")
                sAttribute = "onclick='javascript:ChangeMode(1)'"
            End If
            sbHtmlSource.Append("<td nowrap width='10%' colspan='" & (iSubColCount + 2) & "' align='center' valign='middle' " & sAttribute & " class='" & sClass & "' style='cursor:pointer'><br class='FourPX' />" & sVal & "<br class='FourPX' /><br class='FourPX' /></td>")

            ' Gap
            sbHtmlSource.Append("<td nowrap width='40%' class='BorderRight'>&nbsp;&nbsp;&nbsp;</td>")

            ' Next Button
            sbHtmlSource.Append("<td nowrap width='5%' colspan='" & iSubColCount & "' align='center' valign='middle' >")
            sbHtmlSource.Append("&nbsp;&nbsp;&nbsp;<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Images/next.gif' style='cursor:pointer'  onclick='AddMonth(" & IIf((iMode > 0), "12", "1") & ")' />&nbsp;</td>")
            sbHtmlSource.Append("</tr>")
            ' ------------------------------------------------------------------

            ' ---- Show Summaries ----------------------------------------------
            sbHtmlSource.Append("<tr height='12px'>")

            ' Back Button
            sAttribute = sBaseURL & GetParamString2Drill("2^|3^" & CommonFxn.DateCheck.DateToString(dtStartDate.AddDays(-1)) & "", strParamText) & "&SetText=" & strParamText
            sbHtmlSource.Append(BuildCalendarCell(_dataSet.Tables(1), "", sAttribute, 0))

            ' Gap
            sAttribute = ""
            sbHtmlSource.Append("<td nowrap width='40%' rowspan='2' colspan='2' class='FourPX BorderLeft'>&nbsp;</td>")

            ' Current Displayed Period Caption
            sAttribute = sBaseURL & GetParamString2Drill("2^" & CommonFxn.DateCheck.DateToString(dtStartDate) & "|3^" & CommonFxn.DateCheck.DateToString(dtEndDate) & "", strParamText) & "&SetText=" & strParamText
            sbHtmlSource.Append(BuildCalendarCell(_dataSet.Tables(0), "", sAttribute, 0))

            ' Gap
            sbHtmlSource.Append("<td nowrap width='40%' rowspan='2' colspan='2' class='FourPX BorderRight'>&nbsp;</td>")

            ' Next Button
            dTotalDue = 0
            If Not IsDBNull(_dataSet.Tables(1).Compute("SUM(WorkCount)", "WorkCount > 0")) Then
                dTotalDue = Convert.ToDouble(_dataSet.Tables(1).Compute("SUM(WorkCount)", "WorkCount > 0"))
            End If
            If Not IsDBNull(_dataSet.Tables(0).Compute("SUM(WorkCount)", "WorkCount > 0")) Then
                dTotalDue += Convert.ToDouble(_dataSet.Tables(0).Compute("SUM(WorkCount)", "WorkCount > 0"))
            End If

            sAttribute = sBaseURL & GetParamString2Drill("2^" & CommonFxn.DateCheck.DateToString(dtEndDate.AddDays(1)) & "|3^", strParamText) & "&SetText=" & strParamText
            sbHtmlSource.Append(BuildCalendarCell(_dataSet.Tables(2), "", sAttribute, 0))

            sbHtmlSource.Append("</tr>")
            ' ------------------------------------------------------------------
            sbHtmlSource.Append("</td></tr></table>")


            '========= Build Calendar=============================================================
            sbHtmlSource.Append("<tr><td width='100%' align='center' valign='top' class=''>")
            sbHtmlSource.Append("<table border='0' cellspacing='0' cellpadding='1' width='100%'>")

            ' ---- Format Days -------------------------------------------
            If iMode < 1 Then
                sbHtmlSource.Append("<tr height='24px'>")
                sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "' align='center' valign='middle' class='BorderTop silver ElevenPX Bold'>Sun</td>")
                sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Mon</td>")
                sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Tue</td>")
                sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Wed</td>")
                sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Thu</td>")
                sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Fri</td>")
                sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Sat</td>")
                sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "' align='center' valign='middle' class='BorderTop BorderLeftWhite silver ElevenPX Bold'>Week No.</td>")
                sbHtmlSource.Append("</tr>")
            End If
            ' ------------------------------------------------------------

            ' ---- Initialize Variables ----------------------------------
            If iMode > 0 Then
                iRowCount = 4
                dtDate = dtStartDate
                dtTempDate = dtStartDate
            Else
                iRowCount = Math.Truncate((dtEndDate.Day + CInt(dtStartDate.DayOfWeek)) / 7)
                If ((dtEndDate.Day + CInt(dtStartDate.DayOfWeek)) Mod 7) > 0 Then iRowCount += 1
                dtDate = dtStartDate.AddDays(0 - CInt(dtStartDate.DayOfWeek))
                dtTempDate = dtDate
            End If


            ' ---- Build Calendar ----------------------------------------
            For iRow = 0 To iRowCount - 1
                sbHtmlSource.Append("<tr height='" & ((Convert.ToDouble(sHeight) - 50) / iRowCount) & "px'>")
                sHtmlSource_Row2 = ""

                For iCol = 0 To iColCount - 1
                    If (iCol < iColCount - 1) Then
                        bPrint = (dtDate >= dtStartDate AndAlso dtDate <= dtEndDate)
                        sVal = IIf((iMode > 0), dtDate.ToString("MMM"), dtDate.Day.ToString())
                    Else
                        bPrint = True
                        sVal = IIf((iMode > 0), iRow + 1, Format(DatePart(DateInterval.WeekOfYear, dtDate.AddDays(-1))))
                    End If

                    sAttribute = "" : sHoliday = ""
                    sClass = "BorderTop Bold"
                    If iCol > 0 Then sClass &= " BorderLeft"

                    If bPrint Then
                        If iMode < 1 Then
                            _dr = _dataSet.Tables(3).Select("HolidayDate = '" & dtDate.ToString("dd-MMM-yyyy") & "' ")

                            If (_dr.Length > 0 OrElse iCol = 0 OrElse iCol = iColCount - 2) Then
                                sClass &= " bg17"
                                If _dr.Length > 0 Then : sHoliday = _dr(0)("HolidayDescr")
                                Else : sHoliday = "Weekly Off"
                                End If
                            End If

                        Else : sAttribute = "onclick = ChooseMonth('" & dtDate.ToString("MM/dd/yyyy") & "')"
                    End If
                    End If


                    If (iCol < iColCount - 1) Then
                        sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "'  title='" & sHoliday & "' align='center' valign='middle' " & IIf(bPrint, "", "rowspan='2'") & " " & sAttribute & " class='" & sClass & "'>")
                        sbHtmlSource.Append(" " & IIf(bPrint AndAlso Not String.IsNullOrEmpty(sVal), "<br class='ElevenPX'/><p " & IIf(iMode > 0, " style='cursor:pointer' ", "") & ">" & sVal & "</p><br class='ElevenPX' />", "&nbsp;" & " </td>"))
                    Else
                        sClass &= " bg23"
                        If (iRow > 0) Then sClass &= " BorderTopWhite"
                        sbHtmlSource.Append("<td nowrap colspan='" & iSubColCount & "'  align='center' valign='middle' " & IIf(bPrint, "", "rowspan='2'") & " class='" & sClass & "'>")
                        sbHtmlSource.Append(" " & IIf(bPrint AndAlso Not String.IsNullOrEmpty(sVal), "<br class='ElevenPX' />" & sVal & "<br class='ElevenPX' />" & "<br class='ElevenPX' />", "&nbsp;" & " </td>"))
                    End If

                    If bPrint Then
                        If (iCol < iColCount - 1) Then
                            If iMode > 0 Then
                                sAttribute = sBaseURL & GetParamString2Drill("2^" & CommonFxn.DateCheck.DateToString(dtDate) & "|3^" & CommonFxn.DateCheck.DateToString(dtDate.AddMonths(1).AddDays(-1)) & "", strParamText) & "&SetText=" & strParamText
                                sFilter = "AND DtPart = '" & dtDate.ToString("MMM-yyyy") & "'"
                            Else
                                sAttribute = sBaseURL & GetParamString2Drill("2^" & CommonFxn.DateCheck.DateToString(dtDate) & "|3^" & CommonFxn.DateCheck.DateToString(dtDate) & "", strParamText) & "&SetText=" & strParamText
                                sFilter = " AND DtPart = '" & dtDate.ToString("dd-MMM-yyyy") & "'"
                            End If
                            sHtmlSource_Row2 &= BuildCalendarCell(_dataSet.Tables(0), sFilter, sAttribute, IIf(Trim(sHoliday) <> "", 1, 0))
                        Else
                            If iMode > 0 Then
                                sAttribute = sBaseURL & GetParamString2Drill("2^" & CommonFxn.DateCheck.DateToString(dtTempDate) & "|3^" & CommonFxn.DateCheck.DateToString(dtTempDate.AddMonths(3)) & "", strParamText) & "&SetText=" & strParamText
                                sFilter = "AND DtID >= '" & SetDate2Int(dtTempDate, 6).ToString() & "' AND DtID < '" & SetDate2Int(dtTempDate.AddMonths(3), 6).ToString() & "' "
                            Else
                                sAttribute = sBaseURL & GetParamString2Drill("2^" & CommonFxn.DateCheck.DateToString(dtTempDate) & "|3^" & CommonFxn.DateCheck.DateToString(dtTempDate.AddDays(7)) & "", strParamText) & "&SetText=" & strParamText
                                sFilter = "AND DtID >= '" & SetDate2Int(dtTempDate, 8).ToString() & "' AND DtID < '" & SetDate2Int(dtTempDate.AddDays(7), 8).ToString() & "' "
                            End If
                            sHtmlSource_Row2 &= BuildCalendarCell(_dataSet.Tables(0), sFilter, sAttribute, 2)
                        End If
                    End If
                    If (iCol < iColCount - 1) Then
                        dtDate = IIf((iMode > 0), dtDate.AddMonths(1), dtDate.AddDays(1))
                    Else
                        dtTempDate = IIf((iMode > 0), dtTempDate.AddMonths(3), dtTempDate.AddDays(7))
                    End If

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
            sbHtmlSource.Append("</td></tr></table>")
            sbHtmlSource.Append("<table border='0' cellspacing='0' cellpadding='1' width='100%'>")
            sbHtmlSource.Append("<table border='0' cellspacing='0' cellpadding='1' " & _
                              " style='min-height:" & sHeight & "px;min-width:" & sWidth & "px;max-height:" & sHeight & "px;max-width:" & sWidth & "px;'>")
            sbHtmlSource.Append("<tr>")
            sbHtmlSource.Append("<td nowrap align = 'left' valign= 'middel' class='questext2 Bold' >")
            sbHtmlSource.Append("<span class='bg23'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span>&nbsp;" & IIf(iMode > 0, "Quarterly", "Weekly") & ";&nbsp;&nbsp;")
            If iMode < 1 Then sbHtmlSource.Append("<span class='bg17'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span>&nbsp;Holiday;&nbsp;&nbsp;")
            For Each kvp As KeyValuePair(Of String, String) In _ConfigParam
                arrVal = Split(kvp.Value, "|")
                If arrVal.Length < 2 OrElse Trim(arrVal(0)) = "" OrElse Trim(arrVal(1)) = "" Then Continue For
                sbHtmlSource.Append("<span class='" & Trim(arrVal(1)) & "'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span>&nbsp;" & Trim(arrVal(0)) & ";&nbsp;&nbsp;")
            Next
            sbHtmlSource.Append("</td></tr></table>")
            sbHtmlSource.Append("</table>")
            Return sbHtmlSource.ToString()
        End Function

        Private Function BuildCalendarCell(dt As DataTable, sFilter As String, sDrillURL As String, iCellType As Int16) As String
            Dim sHtmlSource, sClass, sAttribute, aConfig() As String
            Dim jLoop As Integer = 0
            Dim dVal As Double


            sHtmlSource = ""
            For Each kvp As KeyValuePair(Of String, String) In _ConfigParam
                aConfig = kvp.Value.Split("|")
                If aConfig.Length < 4 Then ReDim Preserve aConfig(3)

                dVal = 0 : sAttribute = ""
                If dt IsNot Nothing Then
                    If Not IsDBNull(dt.Compute("SUM(WorkCount)", "recType = '" & Trim(kvp.Key) & "' And WorkCount > 0 " & sFilter)) Then
                        dVal = Convert.ToDouble(dt.Compute("SUM(WorkCount)", "recType = '" & Trim(kvp.Key) & "' And WorkCount > 0 " & sFilter))
                    End If
                End If

                sAttribute = sDrillURL
                sClass = "AncHomePageNormal "
                sClass &= IIf(iCellType > 1, "bg23", IIf(iCellType = 1, "bg17", Trim(aConfig(1))))

                If jLoop = 0 AndAlso Trim(sFilter) <> "" Then sClass &= " BorderLeft"

                If dVal > 0 Then
                    If Trim(aConfig(3)) <> "" Then sAttribute &= "&" & Trim(aConfig(3))
                    sAttribute = "onclick=" & Chr(34) & "javascript:OpenFormParamEx('" & sAttribute & "','', '', '', 0)" & Chr(34)
                Else : sAttribute = ""
                End If

                sHtmlSource &= "<td nowrap align='center' valign='middle' " & sAttribute & " class='" & sClass & "' title='" & aConfig(0) & "' " & IIf(Trim(sAttribute) <> "", " style='cursor:pointer' ", "") & ">"
                sHtmlSource &= IIf(IsNothing(dt), aConfig(0), IIf(dVal > 0, dVal.ToString("##,##0"), "-"))
                sHtmlSource &= "</td>"
                jLoop += 1
            Next
            Return sHtmlSource
        End Function

        Protected Function Load_CalenderData(dtStartDate As DateTime, dtEndDate As DateTime, ByRef sParamString As String) As DataSet
            Dim strActivity, arrParamIDs(), arrParamDs(), arrParamQry(), arrConfig() As String
            arrParamQry = FrontObject.FixURL(Trim(Request("hdParamQry"))).Split("|")
            arrParamIDs = FrontObject.FixURL(Trim(Request("hdParamIDs"))).Split("|")
            arrParamDs = FrontObject.FixURL(Trim(Request("hdParamDs"))).Split("|")

            If (arrParamIDs.Length < arrParamQry.Length) Then ReDim Preserve arrParamIDs(arrParamQry.Length - 1)
            If (arrParamDs.Length < arrParamIDs.Length) Then ReDim Preserve arrParamDs(arrParamIDs.Length - 1)

            sQry = " EXEC InspectionPlanCalendar_Load @StartDate = " & CommonFxn.DateCheck.GetStr2DateToSave(dtStartDate) & ", " & _
               " @EndDate = " & CommonFxn.DateCheck.GetStr2DateToSave(dtEndDate) & ", " & _
               " @ModuleType = " & intModule & ", @SysActivityType = " & intSysType & ", @Mode = " & hdMode.Value & ""

            If Trim(Request("hdActivityCriteriaList_Save")) <> "" Then
                sQry &= " , @ActivityCriteriaFilter = '" & Replace(POFxn.GetActivityCriteriaFilter(Trim(Request("hdActivityCriteriaList_Save")), ""), "'", "''") & "' "
                sParamString &= "|20^" & Trim(Request("hdActivityCriteriaList_Save"))
            End If

            strActivity = Trim(Request("hdActivityConfig"))
            If strActivity <> "" Then
                arrConfig = strActivity.Split("^")
                If arrConfig.Length > 0 AndAlso Trim(arrConfig(0)) <> "" Then
                    sQry &= " , @ActivityID = '" & Replace(Trim(arrConfig(0)), "'", "''") & "' "
                    '  sParamString &= "|25^" & Trim(arrConfig(0)) & "^" & Trim(arrConfig(1))
                End If
            End If

            For intLoop = 0 To arrParamQry.Length - 1
                If Trim(arrParamQry(intLoop)) <> "" AndAlso Trim(arrParamIDs(intLoop)) <> "" Then
                    arrConfig = arrParamQry(intLoop).Split("^")
                    sQry &= " , @" & Trim(arrConfig(0)) & " = '" & Replace(Trim(arrParamIDs(intLoop)), "'", "''") & "' "
                    If (arrConfig.Length > 1 AndAlso Trim(arrConfig(1)) <> "") Then
                        sParamString &= "|" & Val(arrConfig(1)) & "^" & Trim(arrParamIDs(intLoop)) & "^" & Trim(arrParamDs(intLoop))
                    End If
                End If
            Next

            sQry &= "               " & Chr(253) & "                        "
            sQry &= " SELECT dbo.CDate(HolidayDt) As HolidayDate, HolidayDescr,recEnable FROM CompanyHoliday WHERE recEnable = 1 "
            '----------Execute Query-------------------------------------------------------------
            ds = CommonFxn.GetData(sQry)
            Return ds
        End Function

        Private Sub btnReload_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnReload.ServerClick
            spnMain.InnerHtml = BuildCalender()
        End Sub
#End Region

#Region "Common Functions"
        Public Function GetParamString2Drill(ByVal strURLID As String, ByRef strlParamText As String) As String
            Dim ijk As Integer
            Dim strlParamIDs, arrlParamReplaceIDs(), arrlParamIDs(), arrlParamText(), arrRow() As String

            arrlParamReplaceIDs = strURLID.Split("|")
            If Trim(strURLID) = "" Or IsNothing(arrlParamReplaceIDs) Then
                strlParamText = strParamText
                Return strParamString
            End If

            ' ---- Initialize Array --------------------------------------
            If (strParamString Is Nothing) Then strParamString = ""
            arrlParamIDs = strParamString.Split("|")
            If arrlParamIDs.Length < 120 Then ReDim Preserve arrlParamIDs(119)
            If (strParamText Is Nothing) Then strParamText = ""
            arrlParamText = strParamText.Split("|")
            If arrlParamText.Length < 40 Then ReDim Preserve arrlParamText(39)
            ' ------------------------------------------------------------

            ' ---- Set Array ---------------------------------------------
            For ijk = 0 To arrlParamReplaceIDs.Length - 1
                arrRow = arrlParamReplaceIDs(ijk).Split("^")
                If arrRow.Length < 3 Then ReDim Preserve arrRow(2)
                If Val(arrRow(0)) >= 0 And Val(arrRow(0)) < arrlParamIDs.Length Then
                    arrlParamIDs(Val(arrRow(0))) = Trim((arrRow(1)))
                    If Val(arrRow(0)) >= 81 And Val(arrRow(0)) < arrlParamIDs.Length Then
                        arrlParamText(Val(arrRow(0)) - 81) = Trim((arrRow(2)))
                    End If
                End If
            Next
            ' ------------------------------------------------------------

            ' ---- Initialize Array --------------------------------------
            strlParamIDs = "" : strlParamText = ""
            strlParamIDs = Join(arrlParamIDs, "|")
            strlParamText = Join(arrlParamText, "|")
            'For ijk = 0 To arrlParamIDs.Length - 1
            '    strlParamIDs &= IIf(ijk > 0, "|", "") & arrlParamIDs(ijk)
            '    If ijk < arrlParamText.Length Then strlParamText &= IIf(ijk > 0, "|", "") & arrlParamText(ijk)
            'Next
            ' ------------------------------------------------------------
            Return strlParamIDs
        End Function

        Protected Function SetDate2Int(ByVal DtValue As DateTime, ByVal iPrecision As Int16) As Integer
            Dim iTemp As Int32
            Select Case iPrecision
                Case 4
                    iTemp = Val(DtValue.ToString("yyyy"))
                Case 6
                    iTemp = (Val(DtValue.ToString("yyyy")) * 100) + Val(DtValue.ToString("MM"))
                Case 8
                    iTemp = (Val(DtValue.ToString("yyyy")) * 10000) + (Val(DtValue.ToString("MM")) * 100) + Val(DtValue.ToString("dd"))
                Case Else
                    iTemp = 0
            End Select
            Return iTemp
        End Function
#End Region

#Region "Web method"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveLastDetails(ByVal strJsRepID As String, ByVal strJsParamInfo As String, ByVal strJsParamText As String) As Int16
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Not FrontObject.SaveUserSelection(strJsRepID, strJsParamInfo, strJsParamText) Then Return -1
            Return 0
        End Function
#End Region

#Region " Build Client-side Script "
        Protected Function BuildClientSideScript_ActivityCriteriaList() As String
            Dim iLoop, isAny As Integer
            Dim strActivityGenID, strSomeScript, strQry, strValue, arr(), arrActID(), arrCriteriaComboID(), arrDayValue() As String
            Dim dtAct As DataTable
            Dim drAct() As DataRow

            strSomeScript = ""
            '' ---------- Extract Parameters ---------------------------------------------------------------
            strActivityGenID = IIf(intModule > 1, "047", "045")

            strValue = Trim(arrParamString(1))
            arr = strValue.Split("~")
            arrActID = arr(0).Split(",")

            strValue = ""
            If arr.Length > 1 Then strValue = arr(1)
            arrCriteriaComboID = strValue.Split(",")
            If arrCriteriaComboID.Length < arrActID.Length Then ReDim Preserve arrCriteriaComboID(arrActID.Length - 1)

            strValue = ""
            If arr.Length > 2 Then strValue = arr(2)
            arrDayValue = strValue.Split(",")
            If arrDayValue.Length < arrActID.Length Then ReDim Preserve arrDayValue(arrActID.Length - 1)

            isAny = 0
            If arr.Length > 3 Then If Val(arr(3)) > 0 Then isAny = 1
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "SetValueByID('ActivityCriteriaList_Table','html','');" & vbNewLine
            strSomeScript &= "ActivityCriteriaList_Cols = 0;" & vbNewLine
            strSomeScript &= "ActivityCriteriaList_Heading_Rows = 0;" & vbNewLine
            strSomeScript &= "ActivityCriteriaList_Records = 0;" & vbNewLine
            strSomeScript &= "ActivityCriteriaList_setVars(2, " & CommonFxn.User.ScreenType & ", " & Chr(34) & Trim(strActivityGenID) & Chr(34) & ", " & isAny & ");" & vbNewLine
            If Trim(arr(0)) = "" Then Return strSomeScript
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Fetch Activity Details -----------------------------------------------------------
            strQry = " SELECT gdAct.pGenRowID As ActivityID, gdAct.MainDescr As ActivityDescr, ISNULL(gdAct.numVal3,0) AS ActivityTypeID " & _
                " FROM GenMst gdAct " & _
                " Where gdAct.GenID = '" & Trim(strActivityGenID) & "' " & _
                "       AND gdAct.pGenRowID IN ('" & Replace(Trim(arr(0)), ",", "','") & "') "
            dtAct = CommonFxn.GetData(strQry).Tables(0)
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To arrActID.Length - 1
                drAct = dtAct.Select("ActivityID = '" & Trim(arrActID(iLoop)) & "' ")

                If drAct.Length > 0 Then
                    strValue = "|" & Replace(drAct(0).Item("ActivityDescr"), "'", "&#39;") _
                        & "|" & Trim(drAct(0).Item("ActivityID")) _
                        & "|" & Format(drAct(0).Item("ActivityTypeID"), "0") _
                        & "|" & Format(Val(arrCriteriaComboID(iLoop)), "0") _
                        & "|" & Format(Val(arrDayValue(iLoop)), "0")
                    strSomeScript &= "ActivityCriteriaList_addItem('" & strValue & "');" & vbNewLine
                End If
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ActivityCriteriaList_SetIndex(ActivityCriteriaList_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InspectionPlanCalendar,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('InspectionPlanCalendar', InspectionPlanCalendar, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Activity Criteria List ------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("SelectionActivityHTC_JS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/Scripts/SelectionActivity.js")
            sbScript.Append(BuildClientSideScript_ActivityCriteriaList())
            ' ----------------------------------------------------------------------

            ' ==== Selection Criteria ==============================================

            '----- Reset Selection -------------------------------------------------
            sbScript.Append(" function ResetSelection(jIdx) {" & vbNewLine)
            sbScript.Append("   SetValueByID('txtFieldDescr_' + jIdx,'',''); " & vbNewLine)
            sbScript.Append("   SetValueByID('hdFieldID_' + jIdx,'',''); " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Save Selection Criteria -----------------------------------------
            sbScript.Append("function jsSelectionCriteria_Save(){" & vbNewLine)
            sbScript.Append("  var j, iLength, sVal = '', sActivityID = '', sActivityDs = '', sParamString = '', sText = '', sQryParam ='';" & vbNewLine)

            'Activity Save
            sbScript.Append("  iLength = 0;" & vbNewLine)
            sbScript.Append("  for(j = 0; j < getNumeric(GetValueByID('hdActivityFields_Length')); j++) {" & vbNewLine)
            sbScript.Append("    if(iLength>3) break;" & vbNewLine)
            sbScript.Append("    if(GetValueByID('chkActivity_Include_'+j,'chk')){" & vbNewLine)
            sbScript.Append("       sActivityID += GetValueByID('hdActivityID_' + j) + '~';" & vbNewLine)
            sbScript.Append("       sActivityDs += GetValueByID('txtActivityDs_' + j) + '~';" & vbNewLine)
            sbScript.Append("       iLength += 1;" & vbNewLine)
            sbScript.Append("    } " & vbNewLine)
            sbScript.Append("  } //for" & vbNewLine)

            sbScript.Append("  if(iLength<1){ " & vbNewLine)
            sbScript.Append("    alert('Select Activity'); " & vbNewLine)
            sbScript.Append("    SetAttributeByID('txtActivityDs_0','','focus','') " & vbNewLine)
            sbScript.Append("    return false; " & vbNewLine)
            sbScript.Append("  }" & vbNewLine)

            sbScript.Append("  sActivityID = sActivityID + '^' + sActivityDs;" & vbNewLine)
            sbScript.Append("  sActivityID = jsFixURL(sActivityID);" & vbNewLine)
            sbScript.Append("  SetValueByID('hdActivityConfig','', sActivityID);" & vbNewLine)

            'Activity Criteria List Save
            sbScript.Append("  if(!ActivityCriteriaList_Save()) return false;" & vbNewLine)

            ' Set Param String
            sbScript.Append("  sParamString = '" & strRepID & "|';" & vbNewLine)
            sbScript.Append("  sParamString += GetValueByID('hdActivityCriteriaList_Save') + '|';" & vbNewLine)    ' Activity Criteria 
            sbScript.Append("  sParamString += sActivityID + '|';" & vbNewLine)    ' Activity Combo
            sbScript.Append("  sParamString += '||';" & vbNewLine)

            sbScript.Append("  iLength = getInteger(GetValueByID('hdSelectionFields_Length',''));" & vbNewLine)
            sbScript.Append("  for(j = 0; j < iLength; j++) {" & vbNewLine)
            sbScript.Append("     sVal += GetValueByID('hdFieldID_' + j) +'|'; " & vbNewLine)
            sbScript.Append("     sText += GetValueByID('txtFieldDescr_' + j) +'|'; " & vbNewLine)
            sbScript.Append("     sQryParam += GetValueByID('hdFieldParam_' + j) +'|'; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            ' Save User Values
            sbScript.Append("   sParamString += sVal; " & vbNewLine)
            sbScript.Append("   InspectionPlanCalendar.SaveLastDetails('" & Trim(strRepID) & "', jsFixURL(sParamString, false), jsFixURL(sText, false));" & vbNewLine)
            sbScript.Append("   SetValueByID('hdParamIDs', '', jsFixURL(sVal, false));" & vbNewLine)
            sbScript.Append("   SetValueByID('hdParamDs', '', jsFixURL(sText, false));" & vbNewLine)
            sbScript.Append("   SetValueByID('hdParamQry', '', jsFixURL(sQryParam, false));" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("} " & vbNewLine)

           
            sbScript.Append(" function jsActivityCombo_check(objChk){" & vbNewLine)
            sbScript.Append("   if(objChk == null) return;" & vbNewLine)
            sbScript.Append("   var iActivityCount = getInteger(GetValueByID('hdSelectedActivity_Count',''));" & vbNewLine)
            sbScript.Append("   if(objChk.checked){" & vbNewLine)
            sbScript.Append("       iActivityCount = iActivityCount + 1;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else{" & vbNewLine)
            sbScript.Append("       iActivityCount = iActivityCount - 1;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("  SetValueByID('hdSelectedActivity_Count','',iActivityCount);" & vbNewLine)
            sbScript.Append("  SetAttributeByID('btnApply','','visibility',((iActivityCount>3)?'hidden':'visible'));" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            ' ----------------------------------------------------------------------
            ' ======================================================================

            ' ==== Calender ========================================================
            ' ---- Change Month to Year View ---------------------------------------
            sbScript.Append("function ChangeMode(NewMode){" & vbNewLine)
            sbScript.Append("  SetValueByID('" & hdMode.ClientID & "','', NewMode);" & vbNewLine)
            sbScript.Append("  CallSubmit();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Add Month -------------------------------------------------------
            sbScript.Append("function AddMonth(MthNo){" & vbNewLine)
            sbScript.Append("  SetValueByID('" & hdAddValue.ClientID & "','', MthNo);" & vbNewLine)
            sbScript.Append("  CallSubmit();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Select Month Or Year --------------------------------------------
            sbScript.Append("function ChooseMonth(ChoosenMonth){" & vbNewLine)
            sbScript.Append("  SetValueByID('" & hdCurrentDate.ClientID & "', '', ChoosenMonth);" & vbNewLine)
            sbScript.Append("  SetValueByID('" & hdMode.ClientID & "','', 0);" & vbNewLine)
            sbScript.Append("  AddMonth(0);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            ' ======================================================================

            ' ---- Call Submit -----------------------------------------------------
            sbScript.Append("function CallSubmit(){" & vbNewLine)
            sbScript.Append(" if(!jsSelectionCriteria_Save()) return; " & vbNewLine)
            sbScript.Append(" SetAttributeByID('" & btnReload.ClientID & "','','click','');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Reset All -------------------------------------------------------
            sbScript.Append("function jsReset_All(){" & vbNewLine)
            sbScript.Append("  var j, iLength; " & vbNewLine)

            sbScript.Append("  iLength = getInteger(GetValueByID('hdSelectionFields_Length',''));" & vbNewLine)
            sbScript.Append("  for(j = 0; j < iLength; j++) {" & vbNewLine)
            sbScript.Append("       ResetSelection(j);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("  iLength = getInteger(GetValueByID('hdActivityFields_Length',''));" & vbNewLine)
            sbScript.Append("  for(j = 0; j < iLength; j++) {" & vbNewLine)
            sbScript.Append("    SetValueByID('chkActivity_Include_' + j,'chk',false);" & vbNewLine)
            sbScript.Append("  } " & vbNewLine)
            sbScript.Append("  SetValueByID('hdSelectedActivity_Count', '', 0); " & vbNewLine)

            sbScript.Append("   ActivityCriteriaList_AllDelete(); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload(){" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace