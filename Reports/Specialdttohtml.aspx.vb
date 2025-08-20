Imports System.DataType
Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH

    Partial Class Specialdttohtml
        Inherits System.Web.UI.Page
#Region " Initialization "
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public MISReportFxn As MISReports

        Public ds, dsTemp1 As DataSet
        Public dtTemp, Dt0, Dt1, dtFormConfig As DataTable
        Public strRepoID, strReportName, strUReportName, strSelectionCriteria, strSetText, strFullSetText, strSearchID, strSearchText, strSearchGo, _
        strOrderByString, strMoreCriteria, arrMoreCriteria, strURepID, _
        cellvalType, strRefURL, strOptionID, arrParamString(), arrSelectParam(), strReportFooter As String
        Public intDtFormat, intReportMode, intReportAction, intSkipSelSetting, intViewType, iRptType, iDownloadGraph As Integer
        Public fw As System.IO.StreamWriter
        Public strTabRow, strHelpContent, strBaseQry, strTitle, strMailTo, strEmailError, strMailRptName As String
        Public blnFilterApplicable, blnColumnPicker, blnHeaderFreeze As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(Specialdttohtml))

            Dim strRedirectPath, strAttachment, strBody, strMailRowID As String

            strHelpContent = ""

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strSelectionCriteria = FrontObject.FixURL(Trim(Request("setDefValue")))
            strSetText = FrontObject.FixURL(Trim(Request("SetText")))
            strFullSetText = FrontObject.FixURL(Trim(Request("FullSetText")))
            strSearchID = Trim(Request("SearchID"))
            strSearchText = Trim(Request("SearchText"))
            strSearchGo = Trim(Request("SearchGo"))
            strMailTo = Trim(Request("MailTo"))
            intSkipSelSetting = Val(Request("SkipSelSetting"))

            strURepID = Trim(Request("URepID"))             'On Demand Report Generation
            strUReportName = FrontObject.FixURL(Trim(Request("URepName")))

            strRepoID = Trim(Request("ParamInfo"))
            strOptionID = Trim(Request("OptionID"))
            intReportMode = Val(Request("ReportMode"))                  ' 0 - Display on Screen; 1 - Print; 6 - Donload CSV; 7 - Download HTML; 8 - Email
            strMoreCriteria = FrontObject.FixURL(Trim(Request("MoreCriteria")))

            intViewType = Val(Trim(Request("ViewType")))                '0 - General; 1 - Additional Dashboard / TV Screen (Kiosk)

            intReportMode = Val(Request("ReportMode"))                  ' 0 - Display on Screen; 1 - Print; 6 - CSV; 7 - HTML; 8 - Excel; 9 - Doc
            intReportAction = Val(Request("ReportAction"))              ' 0 - Nothing; 8 - Email
            strReportFooter = FrontObject.FixURL(Trim(Request("ReportFooter")))
            iDownloadGraph = Val(Request("DownloadGraph"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID, True) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Get Param Strings ----------------------------------------
            arrParamString = strSelectionCriteria.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            ' -------------------------------------------------------------

            ' -- On Demand Report Generation ------------------------------
            SetRepConfigVars()
            ' -------------------------------------------------------------

            ' -- Written By Ashish Kumar for Hidding  RepID='MIS217ITEM'
            blnColumnPicker = (Trim(strRepoID) = "MIS217ITEM" OrElse ((Trim(strRepoID) = "MIS070" OrElse Trim(strRepoID) = "MIS172") AndAlso Val(arrParamString(38)) > 5))
            ' -------------------------------------------------------------

            ' -- Written By Ashish for Hidding Filter in Case Of RepID='MIS061' and MIS062'
            If Trim(strRepoID) = "MIS061" Or Trim(strRepoID) = "MIS062" Then
                blnFilterApplicable = IIf(intSkipSelSetting > 0, False, True)
            Else
                blnFilterApplicable = True
            End If
            ' -------------------------------------------------------------


            ' -- Initialize Variables -------------------------------------
            MISReportFxn = New MISReports(CommonFxn, Trim(strRepoID), strOptionID, intReportMode, strSelectionCriteria, strSetText, strFullSetText, strMoreCriteria, strURepID, intViewType, iDownloadGraph)
            blnHeaderFreeze = MISReportFxn.blnHeaderFreeze AndAlso UCase(Trim(CommonFxn.User.Browser)) <> "EXPLORER" AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~72")) > 0
            If intViewType < 1 Then MakeMenu()

            strTitle = MISReportFxn.ReportName
            If Trim(strUReportName) = "" Then
                strUReportName = strTitle
                strMailRptName = strUReportName     '
            Else
                If strRepoID = "MIS_MRP01" Then
                    iRptType = Val(arrParamString(21))
                    strTitle = IIf(iRptType > 0, "MRP VS Process ", "MRP VS Production ")
                    strMailRptName = strTitle
                Else
                    strTitle = strUReportName     ' Changed by Abhishek As Configured Report not taking up configured report Name
                    strMailRptName = strUReportName
                End If

            End If
            '' strTitle = strUReportName
            ' -------------------------------------------------------------

            If intReportMode > 5 Then       ' 0 - Display on Screen; 1 - Print; 6 - CSV; 7 - HTML; 8 - Excel; 9 - Doc
                strAttachment = ""
                MISReportFxn.GenerateReport(blnFilterApplicable)
                If intReportAction <> 0 Then       ' Email

                    Dim MailObj As New SendingMails(CommonFxn)
                    If Trim(strMailTo) <> "" Then
                        strAttachment = MISReportFxn.ReportFilePath & MISReportFxn.ReportFileName
                        strBody = "This is an automatic generated email.  Please do not reply to this.<br /><br />Thanks & Regards."

                        If Not MailObj.SendMail("", CommonFxn.User.Name, Trim(strMailTo), strReportName, strBody, MISReportFxn.ReportFileName, False) Then
                            strEmailError = "Error in sending the mail!<br />" & CommonFxn.ErrObj.ErrorMessage
                        Else
                            strEmailError = "Mail for '" & strReportName & "' has being sent to " & Trim(strMailTo)
                        End If
                        Exit Sub
                    Else
                        strAttachment = MISReportFxn.ReportFilePath & MISReportFxn.ReportFileName
                        strAttachment = IIf(strAttachment <> "", "Temp\" & MISReportFxn.ReportFileName, "")
                        strMailRowID = MailObj.DraftMail(strTitle, strTitle, strAttachment)
                        strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Email/SendEmail.aspx?OptionId=" & strOptionID & "&pRowID=" & strMailRowID & "&Mode=1&Param=&URepID=" & strRepoID & "&URepName=" & strMailRptName & "&Attach=" & MISReportFxn.ReportFileName & ""
                    End If
                Else    ' Download CSV, HTML, Excel, Doc
                    Response.ContentType = "application/vnd.ms-excel"
                    strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/" & MISReportFxn.ReportFileName
                End If
                Response.Redirect(strRedirectPath)
            End If

            Me.Title = strTitle
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("Specialdttohtml")
            BuildClientSideScript()
        End Sub


        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function
        Private Sub SetRepConfigVars()
            Dim intLoop, intDays As Integer
            Dim strQry As String
            Dim ds0 As DataSet
            Dim blnDateCVaption As Boolean

            If Trim(strURepID) = "" Then Exit Sub

            ' -- Fetch Report Configuration -------------------------------
            strQry = "Select ReportString, ISNull(DateCaptionValue,'') As DateCaptionValue, UserDtFormat, " & _
                " recDt From UserReports Where pRowID = '" & Trim(strURepID) & " '"  'DE10000004' "
            ds0 = CommonFxn.GetData(strQry)
            If ds0.Tables(0).Rows.Count < 1 Then Exit Sub
            strSelectionCriteria = Trim(ds0.Tables(0).Rows(0).Item("ReportString"))
            arrParamString = strSelectionCriteria.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            ' -------------------------------------------------------------

            ' ----- Update Param String -----------------------------------
            strSelectionCriteria = ""
            intDays = DateDiff(DateInterval.Day, ds0.Tables(0).Rows(0).Item("recDT"), Now)
            For intLoop = 0 To arrParamString.Length - 1
                If intLoop > 0 And intLoop < 4 Then
                    blnDateCVaption = False
                    If Trim(ds0.Tables(0).Rows(0).Item("DateCaptionValue")) <> "" And Mid(ds0.Tables(0).Rows(0).Item("DateCaptionValue"), intLoop, 1) = "1" Then blnDateCVaption = True
                    arrParamString(intLoop) = CommonFxn.DateCheck.ChangeDateFormat(arrParamString(intLoop), ds0.Tables(0).Rows(0).Item("UserDtFormat"), intDtFormat, IIf(blnDateCVaption, intDays, 0))
                End If
                strSelectionCriteria &= IIf(Trim(strSelectionCriteria) <> "", "|", "") & arrParamString(intLoop)
            Next
            '------------------------------------------------------------
        End Sub
        Private Sub MakeMenu()
            If intViewType > 0 Then Exit Sub
            Dim intLoop As Integer

            Dim dr As DataRow

            ' ------ Load an Empty Data Table -----------------------------------------
            ds = CommonFxn.GetData("Select 0 As id, 0 As Parent_ID, Space(255) As Title, " & _
                " Space(255) As URL, Space(255) As Image, 0 As Sequence Where 1=2 ")
            ' -------------------------------------------------------------------------

            ' ------ Add Filter -----------------------------------------------------
            If blnFilterApplicable Then
                dr = ds.Tables(0).NewRow()
                dr("ID") = 1 : dr("Parent_id") = DBNull.Value : dr("Image") = "filter.gif" : dr("Sequence") = intLoop + 1
                dr("Title") = "Filter" : dr("URL") = "javascript:OpenReportForm(0,0,0)"
                ds.Tables(0).Rows.Add(dr)
                intLoop += 1
            End If
            ' -------------------------------------------------------------------------

            ' ------ Add Column Picker ------------------------------------------------
            If blnColumnPicker Then
                dr = ds.Tables(0).NewRow()
                dr("ID") = 2 : dr("Parent_id") = DBNull.Value : dr("Image") = "wizard.gif" : dr("Sequence") = intLoop + 1
                dr("Title") = "Columns" : dr("URL") = "javascript:FieldPicker(" & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & strRepoID & Chr(34) & ")"
                ds.Tables(0).Rows.Add(dr)
                intLoop += 1
            End If
            ' -------------------------------------------------------------------------

            ' ------ Add Print --------------------------------------------------------
            dr = ds.Tables(0).NewRow()
            dr("ID") = 3 : dr("Parent_id") = DBNull.Value : dr("Image") = "print.jpg" : dr("Sequence") = intLoop + 1
            dr("Title") = "Print" : dr("URL") = "javascript:PrintMe()"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1
            ' -------------------------------------------------------------------------

            ' ------ Add Download -----------------------------------------------------
            ' Menu Heading
            dr = ds.Tables(0).NewRow()
            dr("ID") = 4 : dr("Parent_id") = DBNull.Value : dr("Image") = "icon_download.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "Download" : dr("URL") = ""
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' Excel File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 41 : dr("Parent_id") = 4 : dr("Image") = "ms-excel.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "» Excel" : dr("URL") = "javascript:OpenReportForm(2,8,0)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' Document File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 42 : dr("Parent_id") = 4 : dr("Image") = "ms-word.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "» Document" : dr("URL") = "javascript:OpenReportForm(2,9,0)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' CSV File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 43 : dr("Parent_id") = 4 : dr("Image") = "icon_Excel.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "» CSV File" : dr("URL") = "javascript:OpenReportForm(2,6,0)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' HTML File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 44 : dr("Parent_id") = 4 : dr("Image") = "icon_HTML.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "» HTML File" : dr("URL") = "javascript:OpenReportForm(2,7,0)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' XML File
            'dr = ds.Tables(0).NewRow()
            'dr("ID") = 45 : dr("Parent_id") = 4 : dr("Image") = "icon_XML.gif" : dr("Sequence") = intLoop + 1
            'dr("Title") = "» XML File" : dr("URL") = "javascript:OpenReportForm(2,10,0)"
            'ds.Tables(0).Rows.Add(dr)
            'intLoop += 1

            ' Excel Graph
            If MISReportFxn.blnHasGraph Then
                dr = ds.Tables(0).NewRow()
                dr("ID") = 46 : dr("Parent_id") = 4 : dr("Image") = "bar_chart.png" : dr("Sequence") = intLoop + 1
                dr("Title") = "» Graph" : dr("URL") = "javascript:OpenReportForm(2,11,0)"
                ds.Tables(0).Rows.Add(dr)
                intLoop += 1
            End If

            ' -------------------------------------------------------------------------

            ' ------ Add Email --------------------------------------------------------
            ' Menu Heading
            dr = ds.Tables(0).NewRow()
            dr("ID") = 5 : dr("Parent_id") = DBNull.Value : dr("Image") = "Unread.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "Email" : dr("URL") = ""
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' Excel File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 51 : dr("Parent_id") = 5 : dr("Image") = "ms-excel.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "» Excel" : dr("URL") = "javascript:OpenReportForm(2,8,8)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' Document File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 52 : dr("Parent_id") = 5 : dr("Image") = "ms-word.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "» Document" : dr("URL") = "javascript:OpenReportForm(2,9,8)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' CSV File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 53 : dr("Parent_id") = 5 : dr("Image") = "icon_Excel.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "» CSV File" : dr("URL") = "javascript:OpenReportForm(2,6,8)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' HTML File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 54 : dr("Parent_id") = 5 : dr("Image") = "icon_HTML.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "» HTML File" : dr("URL") = "javascript:OpenReportForm(2,7,8)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            '' XML File
            'dr = ds.Tables(0).NewRow()
            'dr("ID") = 55 : dr("Parent_id") = 5 : dr("Image") = "icon_XML.gif" : dr("Sequence") = intLoop + 1
            'dr("Title") = "» XML File" : dr("URL") = "javascript:OpenReportForm(2,10,8)"
            'ds.Tables(0).Rows.Add(dr)
            'intLoop += 1
            ' -------------------------------------------------------------------------

            ' ------ Add Exit ---------------------------------------------------------
            dr = ds.Tables(0).NewRow()
            dr("ID") = 9 : dr("Parent_id") = DBNull.Value : dr("Image") = "Exit.ico" : dr("Sequence") = intLoop + 1
            dr("Title") = "Exit" : dr("URL") = "javascript:CloseME()"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1
            ' -------------------------------------------------------------------------

            ' ------ Bind Menu --------------------------------------------------------
            FrontObject.CreateC1Menu(MainMenu, ds.Tables(0).DefaultView())
            ' -------------------------------------------------------------------------
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register for AJAX v1 -------------------------------
            sbScript.Append("<script language='javascript' src='ajax/common.ashx'></script> " & vbNewLine)
            sbScript.Append("<script language='javascript' src='ajax/BuyerEaseBH.Specialdttohtml,BuyerEaseBH.ashx'></script> " & vbNewLine)
            ' ----- ----------------------------------------------------

            ' ----- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("TableLock", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/TableLock.js")
            ' -----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("   var sURL='', sParam='', sWin='', sSetting='';" & vbNewLine)

            '----------Call Field Picker --------------------------------------
            sbScript.Append("function FieldPicker(sOptID,sRepID) { " & vbNewLine)
            sbScript.Append(" var sVal='ParamInfo='+sRepID+'&OptionID='+sOptID+'&RepID='+sRepID+'&CommunityID=" _
                & "&setDefValue=" & MISReportFxn.FrontObject.FixURL(Trim(strSelectionCriteria), False) & "&SetText=" & MISReportFxn.FrontObject.FixURL(Trim(strSetText), False) & "" _
                & "&MoreCriteria=" & MISReportFxn.FrontObject.FixURL(strMoreCriteria, False) & "&FullSetText=" & MISReportFxn.FrontObject.FixURL(Trim(strFullSetText), False) & "';")

            sbScript.Append(" OpenFormParamEx(jRootPath + '/Reports/fieldpicker.aspx', sVal, '',  'toolbar=no, status=yes, scrollbars=yes', 0);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            '------ Open Selection Or Download / EMail Report -----------------
            sbScript.Append("function OpenReportForm(jReportType, jReportMode, jReportAction) {   " & vbNewLine)
            sbScript.Append("jsOpenReport('" & Trim(strRepoID) & "', '" & Trim(strOptionID) & "', jReportType, jReportMode, jReportAction, ((jReportType > 0) ? 0 : 1), " _
                & " '" & FrontObject.FixURL(Trim(strSelectionCriteria), False) & "', '" & FrontObject.FixURL(Trim(strSetText), False) & "', " _
                & " '" & FrontObject.FixURL(Trim(strFullSetText), False) & "', " _
                & " '" & Trim(strSearchID) & "', '" & Trim(strSearchText) & "', '" & Trim(strSearchGo) & "', " _
                & " '" & FrontObject.FixURL(strMoreCriteria, False) & "', '" & FrontObject.FixURL(Trim(strTitle), False) & "', '" & Trim(strURepID) & "', " _
                & " " & Val(intSkipSelSetting) & ", 0, 0,'',0,0,0, GetValueByID('chkIncludeGraph','nchk'));")
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            '----------Call Print Report---------------------------------------
            sbScript.Append("function jsShowNextPrevReport(iType) {   " & vbNewLine)        ' iType = 1~Next, 0~Prev        
            sbScript.Append(" var sSelectionCriteria, sVar, sDate1 = '', sDate2 = '', iDays;" & vbNewLine)
            sbScript.Append(" sSelectionCriteria ='" & MISReportFxn.FrontObject.FixURL(Trim(strSelectionCriteria), False) & "'; " & vbNewLine)
            sbScript.Append(" if(IsBlank(sSelectionCriteria)) return;" & vbNewLine)
            sbScript.Append(" arrVal =  sSelectionCriteria.split('|');  " & vbNewLine)
            sbScript.Append(" if(arrVal==null||arrVal==undefined||arrVal.length<4) return; " & vbNewLine)
            sbScript.Append(" sDate1 = arrVal[2]; " & vbNewLine)
            sbScript.Append(" sDate2 = arrVal[3]; " & vbNewLine)
            sbScript.Append(" iDays = Math.abs(DateDifferenceV5(sDate1, sDate2, " & intDtFormat & ")); " & vbNewLine)
            sbScript.Append(" iDays++;" & vbNewLine)

            sbScript.Append(" if(iType < 1){ " & vbNewLine)
            sbScript.Append("       sDate2 = jsDateAdd(sDate2, 0 - iDays, 0, " & intDtFormat & "); " & vbNewLine)
            sbScript.Append("       sDate1 = jsDateAdd(sDate1, 0 - iDays, 0, " & intDtFormat & "); " & vbNewLine)
            sbScript.Append("    } " & vbNewLine)
            sbScript.Append(" else{ " & vbNewLine)
            sbScript.Append("       sDate1 = jsDateAdd(sDate1, iDays, 0, " & intDtFormat & "); " & vbNewLine)
            sbScript.Append("       sDate2 = jsDateAdd(sDate2, iDays, 0, " & intDtFormat & "); " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append(" if(IsBlank(sDate1)) sDate1 = GetSystemDateV5(" & intDtFormat & "); " & vbNewLine)
            sbScript.Append(" if(IsBlank(sDate2)) sDate2 = sDate1; " & vbNewLine)
            sbScript.Append(" arrVal[2] = sDate1; " & vbNewLine)
            sbScript.Append(" arrVal[3] = sDate2; " & vbNewLine)
            sbScript.Append(" sVar = arrVal.join('|'); " & vbNewLine)
            sbScript.Append(" if(!IsBlank(sVar)) sSelectionCriteria = sVar; " & vbNewLine)
            sbScript.Append(" jsOpenReport('" & Trim(strRepoID) & "', '" & Trim(strOptionID) & "', 2, " & intReportMode & ", " & intReportAction & ", 1, " _
                                    & " sSelectionCriteria, '" & FrontObject.FixURL(Trim(strSetText), False) & "', " _
                                    & " '" & FrontObject.FixURL(Trim(strFullSetText), False) & "', " _
                                    & " '" & Trim(strSearchID) & "', '" & Trim(strSearchText) & "', '" & Trim(strSearchGo) & "', " _
                                    & " '" & FrontObject.FixURL(strMoreCriteria, False) & "', '" & FrontObject.FixURL(Trim(strTitle), False) & "', '', " _
                                    & " " & Val(intSkipSelSetting) & ", 0, 0, 0, 0, 0, " & intViewType & ");")
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            '----------Call Print Report---------------------------------------
            sbScript.Append("function PrintMe() {   " & vbNewLine)
            sbScript.Append("   var objMenu = document.getElementById('" & MainMenu.ClientID & "');" & vbNewLine)
            sbScript.Append("   if (objMenu != null) objMenu.style.visibility = 'hidden';" & vbNewLine)
            sbScript.Append("   window.print();" & vbNewLine)
            sbScript.Append("   if (objMenu != null) objMenu.style.visibility = 'visible';" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            '--------- Call Drilldown -----------------------------------------
            sbScript.Append(" var sParam1 = '', sParam2 = '', sParam3 = '', sParam4 = '', sParam5 = '';" & vbNewLine)
            sbScript.Append("function DrillDown(jRepLvl, jRepID, jOptionID, jsetDefValue, jSetText, jFullSetText, jSelOpt, jRepType, jSelSkip) {   " & vbNewLine)
            sbScript.Append("   if(getInteger(jRepLvl)  > 0) {   " & vbNewLine)
            sbScript.Append("       jsOpenReport(jRepID, jOptionID, jRepType != undefined ? jRepType : 2, 0, 0, 0, jsetDefValue, jSetText, jFullSetText, '', '', '', '', '', '', jSelSkip != undefined ? jSelSkip : 1 , 0, 0);" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }   " & vbNewLine)

            sbScript.Append("   sParam1 = jRepID; sParam2 = jOptionID; sParam3 = jsetDefValue; sParam4 = jSetText; sParam5 = jFullSetText;" & vbNewLine)

            sbScript.Append("   jsC1Window_Show(jRootPath + '/Helps/MISLevelSelect.aspx?RepID=" & Trim(strRepoID) & "&SelOption='+jSelOpt+'', 'Select Level..', 1, false, false, 360, 400);" & vbNewLine)
            '' sbScript.Append("   window.showModalDialog(jRootPath+'/Helps/MISLevelSelect.aspx?RepID=" & Trim(strRepoID) & "&SelOption='+jSelOpt+'','windFCR','dialogWidth:24;dialogHeight:20;scroll:yes; resizable:yes;edge:sunken;status:no;');" & vbNewLine)
            sbScript.Append("}   " & vbNewLine)

            sbScript.Append("function DrillDown_OnSelected() {   " & vbNewLine)
            sbScript.Append("   var sSelectedID, arr, jRepID, jOptionID, jsetDefValue, jSetText, jFullSetText;" & vbNewLine)

            sbScript.Append("   sSelectedID = GetValueByID('hdDrillDown_SelectedID');" & vbNewLine)
            sbScript.Append("   if(IsBlank(sSelectedID)) return;" & vbNewLine)

            sbScript.Append("   jRepID = sParam1; jOptionID = sParam2; jsetDefValue = sParam3; jSetText = sParam4; jFullSetText = sParam5;" & vbNewLine)

            sbScript.Append("   arr = jsetDefValue.split('$$NEXTLEVEL$$');" & vbNewLine)
            sbScript.Append("   for(i = 0, jsetDefValue = ''; i < arr.length; i++) { " & vbNewLine)
            sbScript.Append("           jsetDefValue += arr[i] + ((i==0) ? sSelectedID : '');" & vbNewLine)
            sbScript.Append("   }   " & vbNewLine)

            sbScript.Append("   jsOpenReport(jRepID, jOptionID, 2, 0, 0, 0, jsetDefValue, jSetText, jFullSetText, '', '', '', '', '', '', 1, 0, 0);" & vbNewLine)
            sbScript.Append("}   " & vbNewLine)
            '------------------------------------------------------------------

            '--------- Call Drilldown - via Show Dialog -----------------------
            'sbScript.Append("function DrillDown(jRepLvl, jRepID, jOptionID, jsetDefValue, jSetText, jFullSetText, jSelOpt) { " & vbNewLine)
            'sbScript.Append("   if(getInteger(jRepLvl) < 1) {   " & vbNewLine)
            'sbScript.Append("       var jLvlID = window.showModalDialog(jRootPath+'/Helps/MISLevelSelect.aspx?SelOption='+jSelOpt+'','windFCR','dialogWidth:24;dialogHeight:20;scroll:yes; resizable:yes;edge:sunken;status:no;');" & vbNewLine)
            'sbScript.Append("  " & vbNewLine)
            'sbScript.Append("       if(jLvlID == null) return;" & vbNewLine)
            'sbScript.Append("       var arr = jsetDefValue.split('$$NEXTLEVEL$$');" & vbNewLine)
            'sbScript.Append("  " & vbNewLine)
            'sbScript.Append("       jsetDefValue = '';" & vbNewLine)
            'sbScript.Append("       for(i=0;i<arr.length;i++)" & vbNewLine)
            'sbScript.Append("           jsetDefValue += arr[i] + ((i==0) ? jLvlID : '');" & vbNewLine)
            'sbScript.Append("   }   " & vbNewLine)

            'sbScript.Append("   jsOpenReport(jRepID, jOptionID, 2, 0, 0, 0, jsetDefValue, jSetText, jFullSetText, '', '', '', '', '', '', 1, 0, 0);" & vbNewLine)
            'sbScript.Append("}   " & vbNewLine)
            '------------------------------------------------------------------

            '----------Call Form ----------------------------------------------
            sbScript.Append("function CallForm(jGenID, jRowID, jType, jType2, jType3, jType4, jSkipSelSetting, jDONOTLoadSelSetting) {   " & vbNewLine)
            sbScript.Append("   var sURL= '';" & vbNewLine)

            sbScript.Append("   switch (jGenID) {" & vbNewLine)
            sbScript.Append("       case 'CUS' :     " & vbNewLine) ' Customer
            sbScript.Append("           sURL = 'Master/AssociateMaster/AssoEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID='+jRowID+'&Mode=1&Param=1|';" & vbNewLine)
            sbScript.Append("           sSetting = 'toolbar=no, status=yes, scrollbars';" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       case 'VEN' :     " & vbNewLine) ' Vendor
            sbScript.Append("           sURL = 'Master/AssociateMaster/AssoEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID='+jRowID+'&Mode=1&Param=1|';" & vbNewLine)
            sbScript.Append("           sSetting = 'toolbar=no, status=yes, scrollbars';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'BPO' :     " & vbNewLine) ' PO Entry
            sbScript.Append("           sURL = 'PO/POEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionID=301015000&Mode=&pRowID='+jRowID+'&Param=';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'MRP' :     " & vbNewLine) 'Item MRP
            sbScript.Append("           sURL = 'MRP/MRPTranx.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionID=302031000&POItemRowID='+jType+'&Mode=1&POMRPHdrID='+jRowID+'';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)

            sbScript.Append("       case 'POI' :     " & vbNewLine) ' PO Item Entry
            sbScript.Append("           sURL = 'PO/POItemEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionID=301015000&mode=&POID='+jType+'&DtlID='+jRowID+'&ItemID=';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'SET' :     " & vbNewLine) ' Style Entry
            sbScript.Append("           sURL = 'Master/ItemMaster/StyleEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionId=301061000&pRowID='+jRowID+'&Mode=1&Param=';" & vbNewLine)
            sbScript.Append("           sSetting = 'toolbar=no, status=yes, scrollbars';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'MET' :     " & vbNewLine) ' Material Entry
            sbScript.Append("           sURL = 'Master/MaterialMaster/MaterialEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionId=301068000&pRowID='+jRowID+'&ItemTypeID='+jType+'&CatgID='+jType2+'&intmode=2&Param=';" & vbNewLine)
            sbScript.Append("           sSetting = 'toolbar=no, status=yes, scrollbars';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'SRE' :     " & vbNewLine) ' Sample Entry
            sbScript.Append("           sURL = 'Sampling/SmplEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionId='+jType+'&Mode=&pRowID='+jRowID+'&Param=';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'INVE' :     " & vbNewLine) ' Invoice Entry
            sbScript.Append("           sURL = 'Shipping/InvoiceEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionId=301031000&pRowID='+jRowID+'&Mode=1&Param=';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'CHLNENT' :     " & vbNewLine) ' Challan Entry
            sbScript.Append("           sURL = 'Inventory/StockTranxEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionId=302021000&ChallanHdrID='+jRowID+'&Mode=1&Param=1|';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'CHLNENTRM' :     " & vbNewLine) ' Challan Entry - RM
            sbScript.Append("           sURL = 'Inventory/StockTranxEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionId=302022000&ChallanHdrID='+jRowID+'&Mode=1&Param=1|';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'DEBITNOTE' :     " & vbNewLine) ' Debit Note Entry
            sbScript.Append("           sURL = 'DebitNote/DebitNoteEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionId=301043000&pRowID='+jRowID+'&Mode=2&Param=';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'VNC' :     " & vbNewLine) ' Vendor Compliance
            sbScript.Append("           sURL = 'Master/Compliance/ComplianceTransNav.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionID=301052000&VendorID='+jRowID+'&AssoMainID=02&CustomerID='+jType2+'&Mode=0&OpenMode=0';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'VAW' :     " & vbNewLine) ' Vendor's Audit Work-sheet 
            sbScript.Append("           sURL = 'Master/Compliance/ComplianceTransEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionId=301052000&VendorID='+jType3+'&AssoMainID=02&CustomerID='+jType2+'&pRowID='+jRowID+'&Mode=' + ( IsBlank(jRowID) ? 1 : 2) +'&Param=';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'REP' :     " & vbNewLine) ' List / Report
            sbScript.Append("           jsOpenReport(jRowID, jType, 1, 0, 0, 0, jType2, jType3, jType4, '', '', '', '', '', '', 1, jSkipSelSetting, jDONOTLoadSelSetting);" & vbNewLine)
            sbScript.Append("	        return;" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'MIS' :     " & vbNewLine) ' MIS Report
            sbScript.Append("           jsOpenReport(jRowID, jType, 2, 0, 0, 0, jType2, jType3, jType4, '', '', '', '', '', '', 1, 0, 0);" & vbNewLine)
            sbScript.Append("	        return;" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'VPO' :     " & vbNewLine) ' VPO Entry
            sbScript.Append("           sURL = 'Inventory/Vendor PO/VPOEntry.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionID='+jType+'&VPOID='+jType2+'&VPOMainID='+jType3+'&VPOMode=2&pRowID='+jRowID+'';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       case 'POTNA' :     " & vbNewLine) ' POTnA
            sbScript.Append("           sURL = 'TnA/TnACalendar.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'OptionID=301016000&POItemRowID='+jRowID+'&TnATypeID=&POTnARowID=&TnAForMaterialID=&ActivityID=';" & vbNewLine)
            sbScript.Append("	        break;" & vbNewLine)
            sbScript.Append("       default :     " & vbNewLine)
            sbScript.Append("           sURL = 'Master/General/GenRight.aspx';" & vbNewLine)
            sbScript.Append("           sParam = 'GenID='+jGenID+'&MainID='+jRowID+'&pRowID=&GenTypeID=05&OptionID=301085000';" & vbNewLine)
            sbScript.Append("           sSetting = 'toolbars=no, scrollbars, status=no, width=560, height=400';" & vbNewLine)
            sbScript.Append("   } // switch" & vbNewLine)

            sbScript.Append("   if(!IsBlank(sURL)) { " & vbNewLine)
            sbScript.Append("       OpenFormParamEx(jRootPath+'/'+sURL, sParam, sWin, sSetting, 0);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            '----------Page Load-----------------------------------------------
            sbScript.Append(" function jsContentPageLoad() { " & vbNewLine)
            sbScript.Append("   InitJS('Specialdttohtml', Specialdttohtml, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)
            If blnHeaderFreeze Then sbScript.Append("   jsFreezeHeader();" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            '----------Header Freeze-----------------------------------------------
            sbScript.Append(" function jsFreezeHeader() { " & vbNewLine)
            sbScript.Append("   var tbl = GetObjectByID('tblHeader1');" & vbNewLine)
            sbScript.Append("   if(tbl != null && tbl.rows.length > 0){" & vbNewLine)
            sbScript.Append("   // For Header Freeze to work properly a row with display:none is required" & vbNewLine)
            sbScript.Append("       var objRow = tbl.insertRow(-1); " & vbNewLine)
            sbScript.Append("       var objCell = objRow.insertCell(0);" & vbNewLine)
            sbScript.Append("       objRow.style.display = 'none';" & vbNewLine)
            sbScript.Append("   var dv = GetObjectByID('dvTableWrapper');" & vbNewLine)
            sbScript.Append("   tbl = GetObjectByID('tblReportHdr');" & vbNewLine)
            sbScript.Append("   dv.style.marginTop = tbl.offsetHeight + 'px';" & vbNewLine)
            sbScript.Append("   TableLock('tblHeader1', 'lockCell', 'Header', 'FirstHeaderCell');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)
            Dim s = CommonFxn.User.Browser
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Trim(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region

    End Class

End Namespace
