Namespace BuyerEaseBH

    Partial Class ConfigureReport
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public ds As New DataSet
        Public dtHdr, dtDemand, dtEmail, dtColumn, dtFormConfig As DataTable

        Public strSelectionCriteria, strSetText, strFullSetText, strDateCaptionText, strMoreCriteria, strpRowID, strRepID, strRepName, _
               StrSearch, strOptionID, arrFrmStare(), arrMoreCriteria() As String
        Public intMode, intAction, intDtFormat, intScheduleType As Int16
        Public blnCanEdit, blnCanView, blnEmail, blnTna, blnShowCommercialInfo As Boolean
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
            Ajax.Utility.RegisterTypeForAjax(GetType(ConfigureReport))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strRepID = Trim(Request("ParamInfo"))
            strRepName = FrontObject.FixURL(Trim(Request("RepName")))
            strOptionID = Request("OptionID")
            strpRowID = Request("pRowID")
            StrSearch = Request("Search")
            strSelectionCriteria = FrontObject.FixURL(Trim(Request("setDefValue")))
            strSetText = FrontObject.FixURL(Trim(Request("SetText")))
            strFullSetText = FrontObject.FixURL(Trim(Request("FullSetText")))
            strDateCaptionText = FrontObject.FixURL(Trim(Request("DateCaptionText")))
            strMoreCriteria = FrontObject.FixURL(Trim(Request("MoreCriteria")))
            intMode = Request("Mode")

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If


            ' blnEmail = True
            '==== Checking for Invoice TnA Rights =====================================
            blnTna = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "052")
            '==========================================================================

            '==== Checking for Commercial Information =================================
            blnShowCommercialInfo = True
            If Trim(strRepID) = "MIS217ITEM" Then blnShowCommercialInfo = CommonFxn.GetOption("301015011") OrElse Not CommonFxn.GetOption("301015044")
            '==========================================================================

            If Not IsNothing(Request("hdCRRowID")) Then strpRowID = Request("hdCRRowID")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            arrMoreCriteria = strMoreCriteria.Split("|")
            If arrMoreCriteria.Length < 10 Then ReDim Preserve arrMoreCriteria(9)

            SetRemoveStatus()
            FillDetail()

            btnUpdate.Attributes.Add("onclick", "return saveValues()")
            btnSaveAs.Attributes.Add("onclick", "return saveValues()")
            btnDelete.Attributes.Add("onclick", "return confirm('Are you sure to delete the Configuration?')")
            Me.Title = "Configure Report - " & strRepName
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("CONFIGUREREPORT")
            BuildClientSideScript()
        End Sub
#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region " Load Data "
        Private Sub FillDetail()
            Dim strQry As String
            Dim dRow As DataRow

            ' ======== Load Query ==========================================================================
            ' -------- Load Header ---------------------------------------------
            strQry = "Select ISNULL(UR.pRowID,'') As pRowID, ISNULL(UR.RepID,'') As RepID, " & _
                " ISNULL(UR.OptionID,'') As OptionID, ISNULL(UR.AllUsers,'') As AllUsers, " & _
                " ISNULL(UR.RepName,'') As RepName, ISNULL(UR.ORepName,'') As ORepName, " & _
                " ISNULL(UR.DateCaptionText,'') As DateCaptionText, ISNULL(UR.DateCaptionValue,'') As DateCaptionValue, " & _
                " ISNULL(Ur.Reportstring,'') As Reportstring, " & _
                " ISNULL(UR.ReportGroupID,'') As ReportGroupID, ISNULL(gm.MainDescr,'') As ReportGroupName, " & _
                " ISNULL(UR.FromUserID,'') As FromUserID, ISNULL(UMSt.UserName,'') As FromUserName, " & _
                " ISNULL(UR.ReportText,'') As ReportText, ISNULL(Ur.MoreCriteria,'') As MoreCriteria, " & _
                " ISNULL(UR.SendBlankMail,0) As SendBlankMail, ISNULL(UR.AttachmentType,0) As AttachmentType, " & _
                " ISNULL(UR.UserDtFormat,1) As UserDtFormat, ISNULL(UR.recEnable,0) As recEnable , " & _
                " ISNULL(UR.ScheduleType,'') As ScheduleType, ISNULL(Ur.Schedule,'') As Schedule, Ur.NextDue, " & _
                " ISNULL(ReportFooter,'') as ReportFooter " & _
                " From UserReports UR " & _
                " Left Join Usermaster UMSt ON UMSt.pUserID = UR.FromUserID " & _
                " LEFT JOIN GenMst gm ON gm.pGenRowID = UR.ReportGroupID " & _
                " Where Ur.pRowID='" & strpRowID & "'"
            ' ------------------------------------------------------------------

            ' -------- Load On-demand ------------------------------------------
            strQry = strQry & "           " & Chr(253) & "            " & _
                 " Select URD.pRowID, ISNULL(URD.URepID,'') As URepID, ISNULL(UMSt.UserName,'') As UserName, " & _
                 " ISNULL(URD.UserID,'') As UserID, ISNULL(URD.ShownType,'') As ShownType, " & _
                 " URD.recDirty, URD.recEnable, URD.recUser, URD.recDt, 0 As RemoveFlag  " & _
                 " From UserReportonDemand URD" & _
                 " Left Join Usermaster UMSt On UMSt.pUserID = URD.UserID " & _
                 " Where URD.URepID = '" & strpRowID & "'"
            ' ------------------------------------------------------------------

            ' -------- Load Email ----------------------------------------------
            strQry = strQry & "           " & Chr(253) & "            " & _
                 " Select URE.pRowID, ISNULL(URE.URepID,'') As URepID, " & _
                 " ISNULL(URE.UserType,'') As UserType, " & _
                 " ISNULL(EmlVew.EmailAddress, URE.UserEmail) As UserEmail, " & _
                 " ISNULL(URE.UserEmailRef, '') As UserEmailRef, ISNULL(EmlVew.DisplayName,'') As DisplayName, " & _
                 " URE.recDirty, URE.recEnable, URE.recUser, URE.recDt, 0 As RemoveFlag  " & _
                 " From UserReportonEmail URE " & _
                 " Left Join EmailAddressBook EmlVew On EmlVew.EmailType= URE.UserType " & _
                 "          And EmlVew.EmailTypeID = URE.UserEmailRef " & _
                 " Where URE.URepID = '" & strpRowID & "'"
            ' ------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            dtDemand = ds.Tables(1)
            dtEmail = ds.Tables(2)
            dtColumn = FrontObject.GetUserColumn(Trim(strRepID), , Trim(strpRowID), strOptionID, , True, blnShowCommercialInfo)
            ' ==============================================================================================

            ' -------- Initialize Datatable ------------------------------------
            If dtHdr.Rows.Count < 1 Then
                strpRowID = ""
                dRow = dtHdr.NewRow()
                dRow.Item("pRowID") = ""
                dRow.Item("RepID") = strRepID
                dRow.Item("OptionID") = strOptionID
                dRow.Item("RepName") = strRepName
                dRow.Item("ORepName") = strRepName
                dRow.Item("ReportGroupName") = ""
                dRow.Item("DateCaptionText") = strDateCaptionText
                dRow.Item("DateCaptionValue") = "1111"
                dRow.Item("Reportstring") = ""
                dRow.Item("UserDtFormat") = intDtFormat
                dRow.Item("recEnable") = 1
                dRow.Item("ReportText") = strSetText
                dRow.Item("MoreCriteria") = strMoreCriteria
                dRow.Item("Reportstring") = ""
                dRow.Item("AllUsers") = ""
                dRow.Item("ReportGroupID") = ""
                dRow.Item("ReportGroupName") = ""
                dRow.Item("FromUserID") = CommonFxn.User.ID
                dRow.Item("FromUserName") = CommonFxn.User.Name
                dRow.Item("SendBlankMail") = 0
                dRow.Item("AttachmentType") = 7
                dRow.Item("ScheduleType") = 1
                dRow.Item("Schedule") = ""
                dRow.Item("ReportFooter") = "" 'strFullSetText
                dtHdr.Rows.Add(dRow)
            Else
                strRepName = dtHdr.Rows(0).Item("ORepName")
                strDateCaptionText = dtHdr.Rows(0).Item("DateCaptionText")
            End If
            ' ------------------------------------------------------------------

            ' -------- Load Comno ----------------------------------------------
            If Not Page.IsPostBack Then
                FrontObject.FillDropDown(cboAttachmentType, "Excel~8|Document~9|CSV~6|HTML~7")
                FrontObject.FindDropDown(cboAttachmentType, dtHdr.Rows(0).Item("AttachmentType"))
            End If
            ' ------------------------------------------------------------------

            ' -------- Check User ----------------------------------------------
            blnCanEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "051")   ''Edit
            blnCanView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")  '  View

            If blnCanEdit Then
                intMode = IIf(Trim(strpRowID) <> "", 2, 1)
            Else
                intMode = 0
            End If
            cboAttachmentType.Enabled = intMode > 0
            btnUpdate.Visible = intMode > 0
            btnDelete.Visible = intMode > 1 And Trim(strpRowID) <> ""
            btnSaveAs.Visible = intMode > 0 And Trim(strpRowID) <> ""
            ' ------------------------------------------------------------------
        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayOnDemand()
            Dim intExShowNoShow As FrontCommon.FormContentShow
            Dim strValue As String
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "OnDemand")
            '================= On Demand Table ======================================================
            Response.Write("<table name='exHdrOnDemand' id='exHdrOnDemand' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Table Caption -------------------------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "OnDemand" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgOnDemand' id='exImgOnDemand' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='1' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='OnDemand' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "OnDemand" & Chr(34) & ")'>")
            Response.Write("On Demands")
            If dtDemand.Rows.Count > 0 Then Response.Write(" [" & Format(dtDemand.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")

            Response.Write("<input type='button' name='btnConfigureReport_OnDemand_AddRow' id='btnConfigureReport_OnDemand_AddRow' onclick='ConfigureReport_OnDemand_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdConfigureReport_OnDemand_AddRowDs' id='hdConfigureReport_OnDemand_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdConfigureReport_OnDemand_AddRowID' id='hdConfigureReport_OnDemand_AddRowID' />")
            Response.Write("<input type='hidden' name='hdConfigureReport_OnDemand_Save' id='hdConfigureReport_OnDemand_Save' />")
            Response.Write("</td>")
            ' --------------------------------------------------------------------------

            ' ---- Radio - Selected or All Users ---------------------------------------
            Response.Write("<td nowrap width='2%' colspan='2' align='center' valign='middle' class='BorderTopSilver questext2 Bold'>")
            Response.Write(FrontObject.BuildHTMLRadioList("Selected Users~0|All Users~1", "ConfigureReport_OnDemand_AllUsers", IIf(Val(dtHdr.Rows(0).Item("AllUsers")) > 0, 1, 0), intMode > 0, "Bold", "javascript:ConfigureReport_OnDemand_OnAllUsersSelected(##VALUE##)", True))
            Response.Write("</td>")
            ' --------------------------------------------------------------------------

            ' ---- Close Option --------------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderLeftWhite BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "OnDemand" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------

            ' ---- Table Contents ------------------------------------------------------
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_ConfigureReport_OnDemand_AddMemberHelpIcon" & Chr(34) & ", " & Chr(34) & "img_ConfigureReport_OnDemand_AddMemberUndoIcon" & Chr(34) & ", ##SHOW##)"

            Response.Write("<tr id='exOnDemand' name='exOnDemand' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' align='center' valign='top' class='BorderLeftSilver BorderRightSilver ' " _
                & " onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<table id='ConfigureReport_OnDemand_Table' name='ConfigureReport_OnDemand_Table' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver' style='display: " & IIf(Val(dtHdr.Rows(0).Item("AllUsers")) > 0, "none", "") & "'>")
            Response.Write("</table>")

            Response.Write("<span id='spnConfigureReport_OnDemand_AssoType' name='spnConfigureReport_OnDemand_AssoType' style='display: " & IIf(Val(dtHdr.Rows(0).Item("AllUsers")) > 0, "", "none") & "' class='questext2'>")
            Response.Write("<input type='checkbox' name='chkConfigureReport_OnDemand_AllUsers_0' id='chkConfigureReport_OnDemand_AllUsers_0' value='1' " & IIf(Val(Mid(dtHdr.Rows(0).Item("AllUsers"), 1, 1)) > 0, " checked ", "") & " />&nbsp;")
            If intMode > 0 Then Response.Write("<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkConfigureReport_OnDemand_AllUsers_0" & Chr(34) & ")'>")
            Response.Write("Employees</a>")
            If CommonFxn.ApplicationValues.Item("NoOfCustomers") >= 0 Then
                Response.Write("&nbsp;&nbsp;&nbsp;")
                Response.Write("<input type='checkbox' name='chkConfigureReport_OnDemand_AllUsers_1' id='chkConfigureReport_OnDemand_AllUsers_1' value='1' " & IIf(Val(Mid(dtHdr.Rows(0).Item("AllUsers"), 2, 1)) > 0, " checked ", "") & " />&nbsp;")
                If intMode > 0 Then Response.Write("<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkConfigureReport_OnDemand_AllUsers_1" & Chr(34) & ")'>")
                Response.Write("Customers</a>")
            End If
            If CommonFxn.ApplicationValues.Item("NoOfVendors") >= 0 Then
                Response.Write("&nbsp;&nbsp;&nbsp;")
                Response.Write("<input type='checkbox' name='chkConfigureReport_OnDemand_AllUsers_2' id='chkConfigureReport_OnDemand_AllUsers_2' value='1' " & IIf(Val(Mid(dtHdr.Rows(0).Item("AllUsers"), 3, 1)) > 0, " checked ", "") & " />&nbsp;")
                If intMode > 0 Then Response.Write("<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkConfigureReport_OnDemand_AllUsers_2" & Chr(34) & ")'>")
                Response.Write("Vendors</a>")
            End If
            Response.Write("</span>")

            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------

            '' Response.Write("<tr><td colspan='6' class='BorderTopSilver NinePX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End OnDemand Table =======================================================
        End Sub
        Public Sub DisplayOnEmail()
            Dim intExShowNoShow As FrontCommon.FormContentShow
            Dim strValue As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "OnEmail")
            '================= On Demand Table ======================================================
            Response.Write("<table name='exHdrOnEmail' id='exHdrOnEmail' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Table Caption -------------------------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "OnEmail" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgOnEmail' id='exImgOnEmail' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='OnEmail' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "OnEmail" & Chr(34) & ")'>")
            Response.Write("On Email")
            If dtDemand.Rows.Count > 0 Then Response.Write(" [" & Format(dtEmail.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")

            Response.Write("<input type='button' name='btnConfigureReport_OnEmail_AddRow' id='btnConfigureReport_OnEmail_AddRow' onclick='ConfigureReport_OnEmail_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdConfigureReport_OnEmail_AddRowDs' id='hdConfigureReport_OnEmail_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdConfigureReport_OnEmail_AddRowID' id='hdConfigureReport_OnEmail_AddRowID' />")
            Response.Write("<input type='hidden' name='hdConfigureReport_OnEmail_Save' id='hdConfigureReport_OnEmail_Save' />")
            Response.Write("</td>")
            ' --------------------------------------------------------------------------

            ' ---- Close Option --------------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderLeftWhite BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "OnEmail" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_ConfigureReport_OnEmail_NewEmailHelpIcon" & Chr(34) & ", " & Chr(34) & "img_ConfigureReport_OnEmail_AddEmailHelpIcon" & Chr(34) & ", ##SHOW##)"

            ' ---- Email List ----------------------------------------------------------
            Response.Write("<tr id='exOnEmail' name='exOnEmail' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver' " _
                & " onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<table id='ConfigureReport_OnEmail_Table' name='ConfigureReport_OnEmail_Table' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------

            ' ---- Table Contents ------------------------------------------------------
            Response.Write("<tr id='exOnEmail' name='exOnEmail' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver' " _
                & " onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<span class='questext2'><br />From User:&nbsp;")
            Response.Write("<input type='text' id='txtConfigureReport_OnEmail_FromUserName' name='txtConfigureReport_OnEmail_FromUserName' value='" & Replace(dtHdr.Rows(0).Item("FromUserName"), "'", "&#39;") & "' readonly class='InputNoBorder questext2 Bold' style='width:200px' />")
            Response.Write("<input type='hidden' id='hdConfigureReport_OnEmail_FromUserID' name='hdConfigureReport_OnEmail_FromUserID' value='" & dtHdr.Rows(0).Item("FromUserID") & "' /> ")
            If intMode <> 0 Then
                strValue = "javascript:jsOpenHelp(" & Chr(34) & "19" & Chr(34) & "," & Chr(34) & "txtConfigureReport_OnEmail_FromUserName" & Chr(34) & "," & Chr(34) & "hdConfigureReport_OnEmail_FromUserID" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",-1,1)"
                Response.Write("&nbsp;<img style='CURSOR: pointer' onclick='" & strValue & "' alt='Select User...' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='25' />")
            End If
            Response.Write("</span>")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------

            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End OnEmail Table =======================================================
        End Sub
        Public Sub DisplayEmailSchedule()
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "EmailSchedule")
            '================= Email Schedule Table =================================================
            Response.Write("<table name='exHdrEmailSchedule' id='exHdrEmailSchedule' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "EmailSchedule" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgEmailSchedule' id='exImgEmailSchedule' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='EmailSchedule' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "EmailSchedule" & Chr(34) & ")'>")
            Response.Write("Email Schedule</a>")
            Response.Write("<input type='hidden' id='hdConfigureReport_OnEmailSchedule_ScheduleString' name='hdConfigureReport_OnEmailSchedule_ScheduleString' value='" & Trim(dtHdr.Rows(0).Item("Schedule")) & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver questext2 Bold'>")
            Response.Write(FrontObject.BuildHTMLRadioList("Daily (hours)~1|Monthly (date)~2|Weekly (day)~3", "ConfigureReport_OnEmailSchedule_ScheduleType", Val(dtHdr.Rows(0).Item("ScheduleType")), intMode > 0, "Bold", "javascript:ConfigureReport_OnEmailSchedule_OnScheduleTypeSelected(##VALUE##)", True))
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderLeftWhite BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "EmailSchedule" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exEmailSchedule' name='exEmailSchedule' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='ConfigureReport_OnEmailSchedule_Table' name='ConfigureReport_OnEmailSchedule_Table' style='width : 100%' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            '' Response.Write("<tr><td colspan='6' class='BorderTopSilver NinePX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End EmailSchedule Table =======================================================
        End Sub
        Public Sub DisplayColumnConfig()
            If dtColumn.Rows.Count < 1 Then Exit Sub

            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ColumnConfig")
            '================= Column Configuration Table ===========================================
            Response.Write("<table name='exHdrColumnConfig' id='exHdrColumnConfig' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ColumnConfig" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgColumnConfig' id='exImgColumnConfig' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ColumnConfig' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ColumnConfig" & Chr(34) & ")'>")
            Response.Write("Column Configuration")
            Response.Write(" [" & Format(dtColumn.Select("SeqNo<9999").Length, "##,##0") & " of " & Format(dtColumn.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            Response.Write("<td nowrap width='3%' id='exColumnConfig' name='exColumnConfig' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderLeftWhite BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ColumnConfig" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exColumnConfig' name='exColumnConfig' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td valign='top' " & IIf(intMode > 0, "width='95%' colspan='3' class='BorderLeftSilver silver'", "width='100%' colspan='6' class='BorderLeftSilver BorderRightSilver silver'") & " >")
            '' Response.Write("<div valign='top' style ='height:320px; overflow-y:auto;' >")
            Response.Write("<table id='FieldPicker_Table' name='FieldPicker_Table' cellspacing='0' cellpadding='1' width='97%' border='0' borderColor='silver' align='center'>")
            Response.Write("</table>")
            '' Response.Write("</div>")
            Response.Write("</td>")

            If intMode > 0 Then
                Response.Write("<td colspan='3' width='5%' align='center' valign='top' class='BorderRightSilver'>")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnFieldPicker_Shuffle_Top' name='btnFieldPicker_Shuffle_Top' onclick='FieldPicker_ShuffleRow(-100)' value='Top'  class='InputButtonBorder XXSmall' style='width:50px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnFieldPicker_Shuffle_Up' name='btnFieldPicker_Shuffle_Up' onclick='FieldPicker_ShuffleRow(-1)' value='Up'  class='InputButtonBorder XXSmall' style='width:50px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnFieldPicker_Shuffle_Dn' name='btnFieldPicker_Shuffle_Dn' onclick='FieldPicker_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:50px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnFieldPicker_Shuffle_Last' name='btnFieldPicker_Shuffle_Last' onclick='FieldPicker_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='width:50px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnFieldPicker_Shuffle_MoveTo' name='btnFieldPicker_Shuffle_MoveTo' onclick='FieldPicker_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:80px' />")
                Response.Write("<span class='NinePX'><br /><br /></span>")

                If UCase(Trim(strRepID)) <> "MIS217ITEM" Then
                    Response.Write("<input type='button' id='btnFieldPicker_ResetOrderBy' name='btnFieldPicker_ResetOrderBy' onclick='FieldPicker_ResetOrderBy()' value='Reset Order By' class='InputButtonBorder XXSmall' style='width:100px' />")
                    Response.Write("<span class='FourPX'><br /><br /></span>")
                End If
                Response.Write("<input type='hidden' name='hdFieldPicker_Save' id='hdFieldPicker_Save' />")
                Response.Write("<input type='hidden' id='hdFieldPicker_SaveMode' name='hdFieldPicker_SaveMode' />")
                Response.Write("</td>")
            End If

            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver NinePX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End ColumnConfig Table =======================================================
        End Sub
        Public Sub DisplayReportFooter()
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ReportFooter")
            '================= Report Footer Table ==================================================
            Response.Write("<table name='exHdrReportFooter' id='exHdrReportFooter' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ReportFooter" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgReportFooter' id='exImgReportFooter' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ReportFooter' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ReportFooter" & Chr(34) & ")'>")
            Response.Write("Report Footer</a></td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderLeftWhite BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ReportFooter" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exReportFooter' name='exReportFooter' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<textarea id='txtRptFooter' name='txtRptFooter' rows='4' cols='80' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='11'>" & Replace(Replace(dtHdr.Rows(0).Item("ReportFooter"), ">", "&gt;"), "<", "&lt;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver NinePX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End ReportFooter Table =======================================================
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strpNewRowID As String
            Dim blnHdrDirty, blnDemandDirty, blnEmailDirty As Boolean
            Dim intL, i, iSeqNo As Integer
            Dim strTemp, arrTemp(), arrVal() As String

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetFormValuesToDataTable()
            blnDemandDirty = GetDemandDetails()
            blnEmailDirty = GetEmailDetails()
            ' -------------------------------------------------------------------------

            ' -- Set Data Table Form Fields -------------------------------------------
            If Not CommonFxn.ChkIntegrity("UserReports", "RepName", "" & Replace(dtHdr.Rows(0).Item("RepName"), "'", "''") & "", "", "", "PRowID <> '" & strpRowID & "'") Then
                SetRemoveStatus("Reports already exist in the database")
                Exit Sub
            End If

            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                SetRemoveStatus("DB Connectivity Failed!")
                Exit Sub
            End If

            ''''''START SAVING HEADER''''''''''''
            'If intHdrchk = 1 Or intMode = 1 Then
            strQry = "Select pRowID From UserReports " & _
                " where pRowID='" & strpRowID & "'"
            ds = CommonFxn.GetData(strQry)

            If ds.Tables(0).Rows.Count = 0 Then
                strpRowID = CommonFxn.GenerateNewID("UserReports")
                strQry = "Insert into UserReports " & _
                    " ( pRowID, LocID, RepID, OptionID, AllUsers, RepName, ReportGroupID, FromUserID, ORepName, ReportString, ReportText, " & _
                    " MoreCriteria, DateCaptionText, DateCaptionValue, UserDtFormat, SendBlankMail, AttachmentType, " & _
                    " ScheduleType, Schedule, ReportFooter, recDirty, recEnable, recUser) " & _
                    " values('" & strpRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strRepID & "', '" & dtHdr.Rows(0).Item("OptionID") & "', '" & Trim(dtHdr.Rows(0).Item("AllUsers")) & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("RepName"), "'", "''") & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ReportGroupID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("ReportGroupID")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("FromUserID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("FromUserID")) & "'") & ", " & _
                    " '" & Replace(Trim(strRepName), "'", "''") & "', " & _
                    " '" & Replace(Trim(strSelectionCriteria), "'", "''") & "', " & _
                    " '" & Replace(Trim(strSetText), "'", "''") & "', " & _
                    " '" & Replace(Trim(strMoreCriteria), "'", "''") & "', " & _
                    " '" & Replace(Trim(strDateCaptionText), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("DateCaptionValue")), "'", "''") & "', " & _
                    " " & intDtFormat & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("SendBlankMail")) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("AttachmentType")) & ", " & _
                    " " & dtHdr.Rows(0).Item("ScheduleType") & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("Schedule")), "'", "''") & "', " & _
                    " '" & Replace(Replace(Replace(Trim(Request("txtRptFooter")), "'", "''"), "&lt;", "<"), "&gt;", ">") & "', " & _
                    " 1, " & Val(dtHdr.Rows(0).Item("recEnable")) & ", '" & CommonFxn.User.ID & "') "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "user Reports") < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    SetRemoveStatus("User Reports Insertion Failed")
                    Exit Sub
                End If
            Else
                strQry = "Update UserReports " & _
                    " set AllUsers = '" & Trim(dtHdr.Rows(0).Item("AllUsers")) & "', " & _
                    " OptionID = '" & dtHdr.Rows(0).Item("OptionID") & "', RepName = '" & Replace(dtHdr.Rows(0).Item("RepName"), "'", "''") & "', " & _
                    " ORepName = '" & Replace(Trim(strRepName), "'", "''") & "', " & _
                    " Reportstring = '" & Replace(Trim(strSelectionCriteria), "'", "''") & "', " & _
                    " ReportText = '" & Replace(Trim(strSetText), "'", "''") & "', " & _
                    " ReportGroupID = " & IIf(Trim(dtHdr.Rows(0).Item("ReportGroupID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("ReportGroupID")) & "'") & ", " & _
                    " FromUserID = " & IIf(Trim(dtHdr.Rows(0).Item("FromUserID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("FromUserID")) & "'") & ", " & _
                    " UserDtFormat = " & intDtFormat & ", " & _
                    " MoreCriteria = '" & Replace(Trim(strMoreCriteria), "'", "''") & "', " & _
                    " DateCaptionText = '" & Replace(Trim(strDateCaptionText), "'", "''") & "', " & _
                    " DateCaptionValue = '" & Replace(Trim(dtHdr.Rows(0).Item("DateCaptionValue")), "'", "''") & "', " & _
                    " SendBlankMail = " & Val(dtHdr.Rows(0).Item("SendBlankMail")) & ", " & _
                    " AttachmentType = " & Val(dtHdr.Rows(0).Item("AttachmentType")) & ", " & _
                    " ScheduleType = " & dtHdr.Rows(0).Item("ScheduleType") & ", " & _
                    " Schedule = '" & Replace(Trim(dtHdr.Rows(0).Item("Schedule")), "'", "''") & "', " & _
                    " ReportFooter = '" & Replace(Replace(Replace(Trim(Request("txtRptFooter")), "'", "''"), "&lt;", "<"), "&gt;", ">") & "', " & _
                    " RecDirty = 1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "', " & _
                    " recEnable = " & Val(dtHdr.Rows(0).Item("recEnable")) & " " & _
                    " Where pRowID='" & strpRowID & "'"
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updated", "User Reports") < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    SetRemoveStatus("user Reports Updation Failed")
                    Exit Sub
                End If
            End If
            'End If

            ''''''''''''''END SAVING HEADER'''''''''''''''''''
            ''''''''''''''STRAT ON DEMAND DETAILS'''''''''''''

            If intMode = 1 Or blnDemandDirty Or blnHdrDirty Then
                For intL = 0 To dtDemand.Rows.Count - 1
                    If intMode = 1 Or Trim(dtDemand.Rows(intL).Item("pRowID")) = "" Then
                        If Val(dtDemand.Rows(intL).Item("RemoveFlag")) = 0 And Trim(dtDemand.Rows(intL).Item("UserID")) <> "" Then
                            strpNewRowID = CommonFxn.GenerateNewID("UserReportonDemand")
                            strQry = " Insert into UserReportonDemand " & _
                                " (pRowID, LocID, URepID, UserID, ShownType, recDirty, recEnable, recUser) values( " & _
                                " '" & Trim(strpNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(strpRowID) & "',  " & _
                                " '" & Trim(dtDemand.Rows(intL).Item("UserID")) & "', " & _
                                " " & Val(dtDemand.Rows(intL).Item("ShownType")) & ", " & _
                                " 1," & Val(dtHdr.Rows(0).Item("recEnable")) & ", '" & CommonFxn.User.ID & "') "
                            If CommonFxn.ExecuteQuery(strQry, strpNewRowID, "Insertion", "On Demand Details") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                SetRemoveStatus("Can Not Insertion the On Demand Details")
                                Exit Sub
                            End If
                        End If
                    Else
                        If Val(dtDemand.Rows(intL).Item("RemoveFlag")) = 0 And Trim(dtDemand.Rows(intL).Item("UserID")) <> "" Then
                            strQry = " Update UserReportonDemand Set " & _
                                 " UserID = '" & Trim(dtDemand.Rows(intL).Item("UserID")) & "' , " & _
                                 " ShownType = " & Val(dtDemand.Rows(intL).Item("ShownType")) & ", " & _
                                 " recUser='" & CommonFxn.User.ID & "', recDt = getdate(),  " & _
                                 " recEnable = " & Val(dtHdr.Rows(0).Item("recEnable")) & " " & _
                                 " Where pRowID = '" & dtDemand.Rows(intL).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(strQry, Trim(dtDemand.Rows(intL).Item("pRowID")), "Updation", "On Demand Details") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                SetRemoveStatus("Can Not Update the On Demand Details")
                                Exit Sub
                            End If
                        Else
                            strQry = "Delete From UserReportonDemand Where pRowID = '" & Trim(dtDemand.Rows(intL).Item("pRowID")) & "'"
                            If CommonFxn.ExecuteQuery(strQry, dtDemand.Rows(intL).Item("pRowID"), "Deletion", "On Demand Details") Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                SetRemoveStatus("Could Not Delete the On Demand Details!")
                                Exit Sub
                            End If
                        End If
                    End If
                Next
            End If

            ''''''''''''''END ON DEMAND DETAILS''''''''''''
            ''''''''''''''STRAT EMAIL DETAILS'''''''''''''
            If intMode = 1 Or blnEmailDirty Or blnHdrDirty Then
                For intL = 0 To dtEmail.Rows.Count - 1
                    If intMode = 1 Or Trim(dtEmail.Rows(intL).Item("pRowID")) = "" Then
                        If Val(dtEmail.Rows(intL).Item("RemoveFlag")) = 0 And Trim(dtEmail.Rows(intL).Item("UserEmail")) <> "" Then
                            strpNewRowID = CommonFxn.GenerateNewID("UserReportOnEmail")
                            strQry = " Insert into UserReportOnEmail " & _
                                " (pRowID, LocID, URepID, UserType, UserEmailRef, UserEmail, recDirty, recEnable,recUser) values( " & _
                                " '" & Trim(strpNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(strpRowID) & "',  " & _
                                " " & IIf(Trim(dtEmail.Rows(intL).Item("UserType")) = "", "Null", "'" & Trim(dtEmail.Rows(intL).Item("UserType")) & "'") & ", " & _
                                " " & IIf(Trim(dtEmail.Rows(intL).Item("UserEmailRef")) = "", "Null", "'" & Trim(dtEmail.Rows(intL).Item("UserEmailRef")) & "'") & ", " & _
                                " '" & Trim(dtEmail.Rows(intL).Item("UserEmail")) & "', " & _
                                " 1, " & Val(dtHdr.Rows(0).Item("recEnable")) & ", '" & CommonFxn.User.ID & "') "
                            If CommonFxn.ExecuteQuery(strQry, strpNewRowID, "Insertion", "On Email Details") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                SetRemoveStatus("Can Not Insertion the On Email Details")
                                Exit Sub
                            End If
                        End If
                    Else
                        If Val(dtEmail.Rows(intL).Item("RemoveFlag")) = 0 AndAlso Trim(dtEmail.Rows(intL).Item("UserEmail")) <> "" Then
                            strQry = " Update UserReportOnEmail Set " & _
                                 " UserEmailRef  =  " & IIf(Trim(dtEmail.Rows(intL).Item("UserEmailRef")) = "", "Null", "'" & Trim(dtEmail.Rows(intL).Item("UserEmailRef")) & "'") & ", " & _
                                 " UserType =  " & IIf(Trim(dtEmail.Rows(intL).Item("UserType")) = "", "Null", "'" & Trim(dtEmail.Rows(intL).Item("UserType")) & "'") & ", " & _
                                 " UserEmail = '" & Trim(dtEmail.Rows(intL).Item("UserEmail")) & "' , " & _
                                 " recUser='" & CommonFxn.User.ID & "', recDt = getdate(), " & _
                                 " recEnable= " & Val(dtHdr.Rows(0).Item("recEnable")) & " " & _
                                 " Where pRowID = '" & dtEmail.Rows(intL).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(strQry, Trim(dtEmail.Rows(intL).Item("pRowID")), "Updation", "On Email Details") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                SetRemoveStatus("Can Not Update the On Email Details")
                                Exit Sub
                            End If
                        Else
                            strQry = "Delete From UserReportOnEmail Where pRowID = '" & Trim(dtEmail.Rows(intL).Item("pRowID")) & "'"
                            If CommonFxn.ExecuteQuery(strQry, dtEmail.Rows(intL).Item("pRowID"), "Deletion", "On Email Details") Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                SetRemoveStatus("Could Not Delete the On Email Details!")
                                Exit Sub
                            End If
                        End If
                    End If
                Next
            End If

            ''''''''''''''END EMAIL DETAILS'''''''''''''
            ''''''''''''''STRAT COLUMN DETAILS'''''''''''''
            strTemp = Trim(Request("hdFieldPicker_Save"))
            If Trim(strTemp) <> "" Then
                arrTemp = Split(strTemp, "|~!")
                strQry = "Delete UserRepColumn Where URepID = '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    SetRemoveStatus("Could not reset your configuration for " & strRepName & " Hierarchy.")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If

                iSeqNo = 0
                For i = 0 To arrTemp.Length - 1
                    arrVal = Split(arrTemp(i), "!~|")
                    If arrVal.Length < 5 OrElse Trim(arrVal(1)) = "" OrElse Trim(arrVal(2)) < 1 Then Continue For

                    iSeqNo += 1
                    strQry = "Insert into UserRepColumn ( UserID, RepID, URepID, ColumnNo, SeqNo , OrderBySeq, FormulaType) " & _
                        " Values( '" & CommonFxn.User.ID & "', '" & strRepID & "', '" & strpRowID & "', " & _
                        " '" & Trim(arrVal(1)) & "', " & iSeqNo & " ,  '" & Trim(arrVal(3)) & "',  " & Val(arrVal(4)) & ") "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        SetRemoveStatus("Could not save your configuration for " & strRepName & " Hierarchy.")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                Next
            End If
            ''''''''''''''END COLUMN DETAILS'''''''''''''

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intAction = 21
            SetRemoveStatus("")
            FillDetail()
        End Sub
        Private Function GetFormValuesToDataTable() As Boolean
            Dim blnDirty As Boolean
            Dim i, iScheduleType As Integer
            Dim strDateCaptionValue, strAllUsers As String

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RepName", Trim(Request("txtName")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "recEnable", Val(Request("ChkEnable")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SendBlankMail", Val(Request("ChkSendBlankMail")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AttachmentType", cboAttachmentType.SelectedValue, blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReportGroupID", Trim(Request("hdReportGroupID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReportGroupName", Trim(Request("txtReportGroupName")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FromUserID", Trim(Request("hdConfigureReport_OnEmail_FromUserID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FromUserName", Trim(Request("txtConfigureReport_OnEmail_FromUserName")), blnDirty)

            iScheduleType = Val(Request("hdConfigureReport_OnEmailSchedule_ScheduleType"))
            iScheduleType = IIf(iScheduleType < 2 Or iScheduleType > 3, 1, iScheduleType)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ScheduleType", iScheduleType, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Schedule", Trim(Request("hdConfigureReport_OnEmailSchedule_ScheduleString")), blnDirty)

            If Trim(dtHdr.Rows(0).Item("OptionID")) = "" Then dtHdr.Rows(0).Item("OptionID") = strOptionID : blnDirty = True
            ' ------ Get Date Scale Checkboxes ---------------------------
            strDateCaptionValue = ""
            For i = 1 To 4
                strDateCaptionValue &= Format(Val(Request("chkScaleDt" & i)), "0")
            Next
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DateCaptionValue", strDateCaptionValue, blnDirty)
            ' ------------------------------------------------------------

            ' ------ Get User Selected -----------------------------------
            strAllUsers = ""
            If Val(Request("hdConfigureReport_OnDemand_AllUsers")) > 0 Then
                strAllUsers = Format(Val(Request("chkConfigureReport_OnDemand_AllUsers_0")), "0") _
                    & Format(Val(Request("chkConfigureReport_OnDemand_AllUsers_1")), "0") _
                    & Format(Val(Request("chkConfigureReport_OnDemand_AllUsers_2")), "0")
            End If
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AllUsers", strAllUsers, blnDirty)
            ' ------------------------------------------------------------

            Return blnDirty
        End Function
        Private Function GetDemandDetails() As Boolean
            Dim arr(), arrRow() As String
            Dim DrRow(), drNew As DataRow
            Dim i As Integer

            arr = Split(Request("hdConfigureReport_OnDemand_Save"), "|~!")
            If Not IsNothing(arr) Then
                For i = 0 To arr.Length - 1
                    If arr(i) <> "" Then
                        arrRow = Split(arr(i), "!~|")
                        If arrRow.Length < 5 Then ReDim Preserve arrRow(4)
                        DrRow = dtDemand.Select("UserID = '" & Trim(arrRow(1)) & "'")

                        If DrRow.Length = 0 Then
                            drNew = dtDemand.NewRow()
                            drNew.Item("pRowID") = Trim(arrRow(0))
                            drNew.Item("UserID") = Trim(arrRow(1))
                            drNew.Item("UserName") = Trim(arrRow(2))
                            drNew.Item("ShownType") = Val(arrRow(3))
                            drNew.Item("RemoveFlag") = Val(arrRow(4))
                            dtDemand.Rows.Add(drNew)
                            GetDemandDetails = True
                        Else
                            If DrRow(0).Item("pRowID") <> Trim(arrRow(0)) _
                                        Or DrRow(0).Item("UserName") <> Trim(arrRow(2)) _
                                        Or DrRow(0).Item("ShownType") <> Val(arrRow(3)) _
                                        Or DrRow(0).Item("RemoveFlag") <> Val(arrRow(4)) Then
                                DrRow(0).Item("pRowID") = Trim(arrRow(0))
                                DrRow(0).Item("UserID") = Trim(arrRow(1))
                                DrRow(0).Item("UserName") = Trim(arrRow(2))
                                DrRow(0).Item("ShownType") = Val(arrRow(3))
                                DrRow(0).Item("RemoveFlag") = Val(arrRow(4))
                                GetDemandDetails = True
                            End If
                        End If
                    End If
                Next
            End If
        End Function
        Private Function GetEmailDetails() As Boolean

            Dim arr(), arrRow() As String
            Dim DrRow(), drNew As DataRow
            Dim i As Integer

            arr = Split(Request("hdConfigureReport_OnEmail_Save"), "|~!")
            If Not IsNothing(arr) Then
                For i = 0 To arr.Length - 1
                    If arr(i) <> "" Then
                        arrRow = Split(arr(i), "!~|")
                        If arrRow.Length < 5 Then ReDim Preserve arrRow(4)
                        DrRow = dtEmail.Select("pRowID='" & Trim(arrRow(0)) & "'")

                        If DrRow.Length = 0 Then
                            drNew = dtEmail.NewRow()
                            drNew.Item("pRowID") = ""
                            drNew.Item("UserEmail") = Trim(arrRow(1))
                            drNew.Item("UserType") = Trim(arrRow(2))
                            drNew.Item("UserEmailRef") = Trim(arrRow(3))
                            drNew.Item("RemoveFlag") = Val(arrRow(4))
                            dtEmail.Rows.Add(drNew)
                            GetEmailDetails = True
                        Else
                            If Trim(DrRow(0).Item("UserEmail")) <> Trim(arrRow(1)) _
                                    Or Trim(DrRow(0).Item("UserType")) <> Trim(arrRow(2)) _
                                    Or Trim(DrRow(0).Item("UserEmailRef")) <> Trim(arrRow(3)) _
                                    Or Val(DrRow(0).Item("RemoveFlag")) <> Val(arrRow(4)) Then
                                DrRow(0).Item("pRowID") = Trim(arrRow(0))
                                DrRow(0).Item("UserEmail") = Trim(arrRow(1))
                                DrRow(0).Item("UserType") = Trim(arrRow(2))
                                DrRow(0).Item("UserEmailRef") = Trim(arrRow(3))
                                DrRow(0).Item("RemoveFlag") = Val(arrRow(4))
                                GetEmailDetails = True
                            End If
                        End If
                    End If
                Next
            End If
        End Function
        Private Function SetRemoveStatus(Optional ByVal int0ErrMsg As String = "")
            lblErrorMsg.Visible = IIf(Trim(int0ErrMsg) = "", False, True)
            lblErrorMsg.Text = Trim(int0ErrMsg)
            SetRemoveStatus = lblErrorMsg.Text
        End Function
        Private Sub btnSaveAs_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSaveAs.ServerClick
            Dim strSrcRowID As String, strOrginalMode As Int16
            strSrcRowID = strpRowID : strOrginalMode = intMode
            strpRowID = "" : intMode = 1

            btnUpdate_ServerClick(sender, e)
            If lblErrorMsg.Visible Then strpRowID = strSrcRowID : intMode = strOrginalMode
        End Sub
#End Region

#Region " Delete Data "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strQry As String

            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                SetRemoveStatus("DB Connectivity Failed!")
                Exit Sub
            End If

            ''''''''''''''STRAT COLUMN DETAILS'''''''''''''

            'strQry = "Delete UserRepColumn Where repID = '" & strRepID & "' And UserID = '" & DataObject.UserID & "' "
            strQry = "Delete UserRepColumn " & _
                " Where URepID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                SetRemoveStatus("Could not reset Columnyour configuration.")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ''''''''''''''END COLUMN DETAILS'''''''''''''

            ''''''''''''''STRAT ON DEMAND DETAILS'''''''''''''
            strQry = "Delete From UserReportonDemand " & _
                " Where URepID = '" & strpRowID & "'"
            If CommonFxn.ExecuteQuery(strQry) Then
                SetRemoveStatus("Could not Delete the On Demand Details!")
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ''''''''''''''END ON DEMAND DETAILS''''''''''''

            ''''''''''''''STRAT EMAIL DETAILS'''''''''''''
            strQry = "Delete From UserReportOnEmail " & _
                " Where URepID = '" & strpRowID & "'"
            If CommonFxn.ExecuteQuery(strQry) Then
                SetRemoveStatus("Could not Delete the On Demand Details!")
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ''''''''''''''END EMAIL DETAILS'''''''''''''

            ''''''START TEAM HEADER''''''''''''
            strQry = "Delete From UserReports " & _
                " Where pRowID = '" & strpRowID & "'"
            If CommonFxn.ExecuteQuery(strQry) Then
                SetRemoveStatus("Could not Delete the Report Configuration Header!")
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ''''''''''''''END HEADER'''''''''''''''''''

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intAction = 21
            strpRowID = ""
            SetRemoveStatus("")
            ' FillDetail()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_ConfigureReport_OnDemand() As String

            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "ConfigureReport_OnDemand_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtDemand.Rows.Count - 1
                strSomeScript &= "ConfigureReport_OnDemand_addItem(" _
                    & " '" & Replace(Trim(dtDemand.Rows(iLoop).Item("UserName")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtDemand.Rows(iLoop).Item("UserID")) & "', " _
                    & " '" & Trim(dtDemand.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Val(dtDemand.Rows(iLoop).Item("ShownType")) & "', " _
                    & " '" & Val(dtDemand.Rows(iLoop).Item("RemoveFlag")) & "');" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ConfigureReport_OnDemand_SetIndex(ConfigureReport_OnDemand_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_ConfigureReport_OnEmail() As String

            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "ConfigureReport_OnEmail_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtEmail.Rows.Count - 1
                strSomeScript &= "ConfigureReport_OnEmail_addItem(" _
                    & " '" & Trim(dtEmail.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtEmail.Rows(iLoop).Item("UserEmailRef")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtEmail.Rows(iLoop).Item("UserEmail")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtEmail.Rows(iLoop).Item("UserType")) & "', " _
                    & " '" & Val(dtEmail.Rows(iLoop).Item("RemoveFlag")) & "');" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ConfigureReport_OnEmail_SetIndex(ConfigureReport_OnEmail_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Load Schedule --------------------------------------------------------------------
            strSomeScript &= "ConfigureReport_OnEmail_LoadSchedule(" & Chr(34) & Trim(dtHdr.Rows(0).Item("Schedule")) & Chr(34) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_ConfigureReport_FieldPicker() As String
            Dim p As Integer
            Dim strSomeScript As String
            Dim IsNoneChecked As Boolean

            strSomeScript = ""
            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "FieldPicker_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " & IIf(UCase(Trim(strRepID)) <> "MIS217ITEM", 0, 1) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- If Any Checked, Check ALL --------------------------------------------------------
            IsNoneChecked = dtColumn.Select("ISNULL(SeqNo,9999) < 9999").Length < 1
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Show Rows ------------------------------------------------------------------------
            For p = 0 To dtColumn.Rows.Count - 1
                strSomeScript &= "FieldPicker_addItem(" & p & ", " _
                    & " '" & Replace(Trim(dtColumn.Rows(p).Item("ColumnName")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtColumn.Rows(p).Item("ColumnNo")), "'", "&#39;") & "', " _
                    & " " & IIf(IsNoneChecked Or Val(dtColumn.Rows(p).Item("SeqNo")) < 9999, "1", "0") & ",  " _
                    & " " & Val(dtColumn.Rows(p).Item("recOrderBy")) & ", " _
                    & " " & Val(dtColumn.Rows(p).Item("OrderBySeq")) & ", " _
                    & " '" & Replace(Trim(dtColumn.Rows(p).Item("FormulaTypeDs")), "'", "&#39;") & "',  " _
                    & " " & Val(dtColumn.Rows(p).Item("FormulaType")) & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "SetAttributeByID('ancFieldPicker_ShowAll', 'html','visibility','visible');" & vbNewLine
            strSomeScript &= "SetValueByID('ancFieldPicker_LoadMsg', 'html','Column Name');" & vbNewLine
            strSomeScript &= "if(FieldPicker_ListIndex < FieldPicker_Heading_Rows) FieldPicker_SetIndex(FieldPicker_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ConfigureReport,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('CONFIGUREREPORT', ConfigureReport, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- On Demand -------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ConfigureReport_OnDemand_JS", "Scripts/ConfigureReport_OnDemand.js")
            sbScript.Append(BuildClientSideScript_ConfigureReport_OnDemand())
            '' ----------------------------------------------------------------------

            '' ---- Email -----------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ConfigureReport_OnEmail_JS", "Scripts/ConfigureReport_OnEmail.js")
            sbScript.Append(BuildClientSideScript_ConfigureReport_OnEmail())
            '' ----------------------------------------------------------------------

            '' ---- Field Picker ----------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ConfigureReport_FieldPicker_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/FieldPicker.js")
            sbScript.Append(BuildClientSideScript_ConfigureReport_FieldPicker())
            '' ----------------------------------------------------------------------

            '' ---- Save Values -----------------------------------------------------
            sbScript.Append("function saveValues() {" & vbNewLine)
            sbScript.Append("   var oObj, iUserCount = 0, iEmailCount = 0, iScheduleCount = 0;" & vbNewLine)

            sbScript.Append("   oObj = GetObjectByID('txtName');" & vbNewLine)
            sbScript.Append("   if(oObj != null && IsBlank(oObj.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Report Name.'); oObj.focus(); return false;  }" & vbNewLine)

            sbScript.Append("   iUserCount  = ConfigureReport_OnDemand_Save();" & vbNewLine)
            sbScript.Append("   iEmailCount = ConfigureReport_OnEmail_Save();" & vbNewLine)
            sbScript.Append("   iScheduleCount = ConfigureReport_OnEmail_SaveSchedule();" & vbNewLine)

            sbScript.Append("   if(iEmailCount < 0) " & vbNewLine)
            sbScript.Append("   { alert('Please Specify Valid Email Address.'); return false;  }" & vbNewLine)

            sbScript.Append("   if(iUserCount + iEmailCount < 1 && getNumeric(GetValueByID('hdConfigureReport_OnDemand_AllUsers')) < 1) " & vbNewLine)
            sbScript.Append("   { alert('Please select at least ONE user and/or Email Address.'); return false;  }" & vbNewLine)

            sbScript.Append("   if(iEmailCount > 0 && iScheduleCount < 1) " & vbNewLine)
            sbScript.Append("   { alert('Email Address is specified, but the emails cannot go without specifying a schedule.'); return false;  }" & vbNewLine)

            sbScript.Append("   if(iEmailCount < 1 && iScheduleCount > 0) " & vbNewLine)
            sbScript.Append("   { alert('Schedule is specified for Email generation, please select at least ONE Email Address.'); return false;  }" & vbNewLine)

            sbScript.Append("   if(FieldPicker_Records > 0 && !FieldPicker_Save(1)) return false;" & vbNewLine)

            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intAction = 21 Then
                sbScript.Append("var oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("if(oForm != null) {" & vbNewLine)
                sbScript.Append("   var oObj = GetParentObjectByID('hdExistingConfigRowID');" & vbNewLine)
                sbScript.Append("   if(oObj != null) { " & vbNewLine)
                sbScript.Append("       oObj.value = '" & strpRowID & "';" & vbNewLine)
                sbScript.Append("       oForm.submit();" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
                sbScript.Append("CloseME();" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
