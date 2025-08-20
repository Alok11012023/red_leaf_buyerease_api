Imports System.Web.Mail
Imports System.Data
Imports System
Imports OpenPop.Pop3
Imports OpenPop.Mime
Imports OpenPop.Pop3.Exceptions
Imports Message = OpenPop.Mime.Message
Imports System.Net
Imports System.Security.Cryptography.X509Certificates
Imports System.Net.Security

Public Class RepFxnMail
    Dim RepFxn As ReportFxn
    Dim RepPDfView As PDFReportFunction
    Dim MISReportFxn As MISReports
    Dim CommonXML As New XMLCommon
    Public CommonFxn As CommonLayer.Common
#Region " Class level Variables & Constructor "
    Private Common As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon
    Private ds As DataSet
    Public intDtFormat As Integer
    Public strOptionID As Integer
    Private fw As System.IO.StreamWriter
    Public blnFilterApplicable, blnFieldPickerApplicable, HasData As Boolean
    Public dtUserColumnHdr As DataTable
    Dim dtNewReport As DataTable
    Public dtNewdate, dtFrom, dtTo As DateTime
    Private strQry, strErrorMessage, strCampaignID, strOrderByString As String
    Public Sub New(ByVal CommonObject As CommonLayer.Common, Optional ByVal OptionID As String = "")
        Common = CommonObject
        FrontObject = New BuyerEaseBH.FrontCommon(Common)
        intDtFormat = IIf(Common.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
        strOptionID = OptionID
    End Sub
    Public Property ErrorMessage() As String
        Get
            ErrorMessage = strErrorMessage
        End Get
        Set(ByVal Value As String)
            strErrorMessage = Value
        End Set
    End Property
#End Region

#Region " Load Mail Credentials "
    Private strEmailSuffix, strSMTPHost, strSMTPUser, strSMTPPwd, strPOPHost As String
    Private intSMTPPort, intPOPPort As Integer
    Private pop3Client As Pop3Client()
    Private blnCopy2Self, blnEnableSSL As Boolean
    'Private <int, Message> messages As Dictionary
    Private smtpClient As System.Net.Mail.SmtpClient
    Private Function LogonToSMTP() As Boolean
        ' ---- Load Credientials --------------------------------
        InitMailCredentials()
        ' -------------------------------------------------------

        ' ---- Logon to SMTP Server -----------------------------
        Try
            smtpClient = New System.Net.Mail.SmtpClient(strSMTPHost, intSMTPPort)
            If Trim(strSMTPUser) <> "" Then
                smtpClient.Credentials = New System.Net.NetworkCredential(strSMTPUser, strSMTPPwd)
            End If
            smtpClient.EnableSsl = blnEnableSSL
            ServicePointManager.ServerCertificateValidationCallback = Function(s As Object, certificate As X509Certificate, chain As X509Chain, sslPolicyErrors As SslPolicyErrors) True
            ServicePointManager.SecurityProtocol = CType(48, SecurityProtocolType) Or CType(192, SecurityProtocolType) Or CType(768, SecurityProtocolType) Or CType(3072, SecurityProtocolType)
        Catch ex As Exception
            ErrorMessage = ex.Message
            Return False
        End Try
        ' -------------------------------------------------------
        Return True
    End Function
    Private Sub InitMailCredentials()
        ' ---- Initialize Mail Credentials ----------------------
        strEmailSuffix = "" : strSMTPHost = "localhost" : strSMTPUser = "" : strSMTPPwd = "" : strPOPHost = ""
        intSMTPPort = "25" : intPOPPort = "110" : blnCopy2Self = False : blnEnableSSL = False
        ' -------------------------------------------------------

        ' ---- Get Company Configuration ------------------------
        strQry = "Select EmailSuffix, SMTPHost, SMTPPort, SMTPUser, SMTPPwd, EnableSSL, " & _
            " Copy2Self,POP3Host,POP3Port From CompanyMaster "
        ds = Common.GetData(strQry)
        ' -------------------------------------------------------

        ' ---- Load Mail Credentials ---------------------------
        If ds.Tables(0).Rows.Count > 0 Then
            strEmailSuffix = Trim(ds.Tables(0).Rows(0).Item("EmailSuffix"))
            If Trim(ds.Tables(0).Rows(0).Item("SMTPHost")) <> "" Then strSMTPHost = Trim(ds.Tables(0).Rows(0).Item("SMTPHost"))
            If ds.Tables(0).Rows(0).Item("SMTPPort") > 0 Then intSMTPPort = ds.Tables(0).Rows(0).Item("SMTPPort")
            strSMTPUser = Trim(ds.Tables(0).Rows(0).Item("SMTPUser"))
            strSMTPPwd = ds.Tables(0).Rows(0).Item("SMTPPwd")
            blnCopy2Self = ds.Tables(0).Rows(0).Item("Copy2Self") = 1
            blnEnableSSL = ds.Tables(0).Rows(0).Item("EnableSSL") = 1
            If ds.Tables(0).Rows(0).Item("POP3Port") > 0 Then intPOPPort = ds.Tables(0).Rows(0).Item("POP3Port")
            strPOPHost = Trim(ds.Tables(0).Rows(0).Item("POP3Host"))
        End If
        ' -------------------------------------------------------
    End Sub
#End Region

#Region " Prepare Report-set Due "
    Private dtReport, dtMail As DataTable
    Public ReadOnly Property TotalReports() As Integer
        Get
            TotalReports = dtReport.Rows.Count
        End Get
    End Property
    Public Sub LoadReportSet()
        strQry = "Select sMaster.*, UM.UserName as Created_by  From userReports sMaster  " & _
                " Left Join UserMaster UM  on UM.pUserID=sMaster.RecUser " & _
                " Where sMaster.NextDue < getdate() and sMaster.recEnable = 1 and sMaster.pRowID  " & _
                " in(Select URePID From UserReportOnEmail Where recEnable = 1) "
        ds = Common.GetData(strQry)
        dtReport = ds.Tables(0)
    End Sub
    Public Sub LoadRecipient(ByVal str0URepID As String)
        strQry = "Select ur.UserEmail, ISNULL(em.DisplayName,'') As UserName" & _
            " From UserReportOnEmail ur" & _
            " Left Join EmailAddressBook em on em.EmailTypeID = ur.userEmailRef And em.EmailType = ur.UserType" & _
            " Where ur.URepID = '" & str0URepID & "' and ur.recEnable = 1 "
        ds = Common.GetData(strQry)
        dtMail = ds.Tables(0)
    End Sub
    Public Sub MoveToNextReport()
        intReportLoop += 1
    End Sub
    Public Sub SetReportNextDue()
        If intSuccessReportCount < 1 Then Exit Sub

        'Update DataBase
        dtNewdate = GetNextDue(dtReport.Rows(intReportLoop).Item("ScheduleType"), dtReport.Rows(intReportLoop).Item("Schedule"), dtReport.Rows(intReportLoop).Item("NextDue"))
        strQry = " Update userReports " & _
            " Set NextDue = '" & Format(dtNewdate, "dd-MMM-yyyy hh:mm:ss tt") & "', " & _
            " ReportString = '" & dtReport.Rows(intReportLoop).Item("ReportString") & "' " & _
            " Where pRowID = '" & dtReport.Rows(intReportLoop).Item("pRowID") & "' "
        If Common.ExecuteQuery(strQry, dtReport.Rows(intReportLoop).Item("pRowID"), "User Reports", "User Reports") < 0 Then
            Common.ExecuteQuery("ROLLBACK TRAN")
            Exit Sub
        End If

        MoveToNextReport()
        Message = Nothing
    End Sub
    Private Function GetNextDue(ByVal lnGndSchPrd As Long, ByVal lcGndSchHr As String, ByVal NextDue As DateTime) As DateTime
        Dim lnStrPos As Long
        Dim lnWeekDay As Double
        'Dim lcGndSchHr As String
        Dim lnToday, lnMthDay, lnTotMth, lnLastDay, lnHrNow, lnDayHr As Integer
        Dim NextTime As Date = Now
        Dim lnDtNow As Date
        Dim arr() As String
        lcGndSchHr = "0~" & lcGndSchHr
        arr = lcGndSchHr.Split("~")
        If lnGndSchPrd = 3 Then         'Week
            lnToday = Now.DayOfWeek()
            For lnWeekDay = 1 To arr.Length
                lnStrPos = lnToday + lnWeekDay - IIf(lnToday + lnWeekDay > 7, 7, 0)
                If Val(arr(lnStrPos)) > 0 Then
                    'GetNextDue = Now.AddDays(lnWeekDay)
                    GetNextDue = Convert.ToDateTime(Now.AddDays(lnWeekDay).ToString("dd-MMM-yyyy"))
                    Exit Function
                End If
            Next
            GetNextDue = Now.AddDays(7)
            Exit Function
        End If

        lnTotMth = Now.DaysInMonth(Year(Now), Month(Now))
        If lnGndSchPrd = 2 Then ' Monthly
            lnToday = Day(Now())
            For lnMthDay = 1 To lnTotMth
                lnStrPos = lnToday + lnMthDay - IIf(lnToday + lnMthDay > lnTotMth, lnTotMth, 0)
                If Val(arr(lnStrPos)) > 0 Then
                    GetNextDue = Now.AddDays(lnMthDay)
                    Exit Function
                End If
                If lnStrPos = lnTotMth Then ' Take care for the schedule of 31, in case of Feb, April, June...
                    For lnLastDay = lnStrPos + 1 To 31
                        If Val(Mid(lcGndSchHr, lnLastDay, 1)) > 0 Then
                            GetNextDue = Now.AddDays(lnMthDay)
                            Exit Function
                        End If
                    Next
                End If
            Next
            GetNextDue = Now.AddDays(lnTotMth)
            Exit Function
        End If

        '&& Daily
        If lnGndSchPrd = 1 Then ' Daily
            lnDtNow = Now()
            lnHrNow = Now.Hour
            For lnDayHr = 1 To arr.Length
                lnStrPos = lnHrNow + lnDayHr - IIf(lnHrNow + lnDayHr > 24, 24, 0)
                If Val(arr(lnStrPos)) > 0 Then
                    lnDtNow = DateAdd(DateInterval.Day, IIf(lnHrNow + lnDayHr < 24, 0, 1), lnDtNow)
                    lnHrNow = (lnHrNow + lnDayHr) Mod 24
                    GetNextDue = CDate(Year(lnDtNow) & "/" & Month(lnDtNow) & "/" & Day(lnDtNow) & " " & lnHrNow & ":00")
                    Exit Function
                End If
            Next
        End If
        GetNextDue = DateAdd(DateInterval.Day, 1, Now())
        Exit Function
    End Function
#End Region

#Region " Run Reports "
    Public intReportLoop, intSuccessReportCount As Integer
    Public ReadOnly Property ReportLoop() As Integer
        Get
            ReportLoop = intReportLoop
        End Get
    End Property
    Public ReadOnly Property SuccessReportCount() As Integer
        Get
            SuccessReportCount = intSuccessReportCount
        End Get
    End Property
    Public Function PrepareToSend() As Boolean

        ' ---- SMTP Authentication ------------------------------
        If Not LogonToSMTP() Then Return False
        ' -------------------------------------------------------

        intReportLoop = 0 : intSuccessReportCount = 0

        Return True
    End Function
    Public Function FetchReport() As String
        FetchReport = ""
        Try
            If intReportLoop < dtReport.Rows.Count Then
                FetchReport = Trim(dtReport.Rows(intReportLoop).Item("RepName"))
            End If
        Catch ex As Exception
            ErrorMessage = ex.Message
            FetchReport = ""

        End Try
    End Function
    Public Function GenerateReport() As Boolean
        Try
            If intReportLoop < dtReport.Rows.Count Then
                GenerateReport = GenerateAReport(dtReport.Rows(intReportLoop).Item("pRowID"))
                If GenerateReport Then intSuccessReportCount += 1
            End If
        Catch ex As Exception
            ErrorMessage = ex.Message
            Return False
        End Try
        Return True
    End Function
#End Region

#Region " Draft Mail "
    Private Message As New System.Net.Mail.MailMessage
    Private intMailLoop, intSuccessMailCount As Integer
    Public ReadOnly Property MailLoop() As Integer
        Get
            MailLoop = intMailLoop
        End Get
    End Property
    Public ReadOnly Property SuccessMailCount() As Integer
        Get
            SuccessMailCount = intSuccessMailCount
        End Get
    End Property
    Public ReadOnly Property TotalMails() As Integer
        Get
            TotalMails = dtMail.Rows.Count
        End Get
    End Property
    Private Function GenerateAReport(ByVal strURepID As String) As Boolean
        Dim strRepName, strEmail As String
        ' --- Generate Report -----------------------------------
        strRepName = MakeReportFile(strURepID)
        If Trim(strRepName) = "" Then Return False
        ' -------------------------------------------------------

        ' --- Load Mail Address ---------------------------------
        LoadRecipient(strURepID)
        If dtMail.Rows.Count < 1 Then
            ErrorMessage = "No Email Address(es) are specified for the report!"
            Return False
        End If
        intMailLoop = 0 : intSuccessMailCount = 0
        ' -------------------------------------------------------

        ' ==== Build Mail Message =============================================
        Message = New System.Net.Mail.MailMessage

        ' --- Get Sender's Email Address ------------------------
        If Trim(strSMTPUser) = "" Then
            strEmail = "BuyerEase" & "@" & strEmailSuffix
        Else
            strEmail = Trim(strSMTPUser) & IIf(InStr(strSMTPUser, "@") > 0, "", "@" & strEmailSuffix)
        End If

        Message.From = New System.Net.Mail.MailAddress(strEmail)
        ' -------------------------------------------------------

        ' --- Write Mail ----------------------------------------
        Message.Subject = Trim(dtReport.Rows(intReportLoop).Item("RepName"))
        Message.IsBodyHtml = True
        Message.Body = "Please find enclosed the report"

        ' --- Send Report link in Mail
        Dim sPathWebGlobal = MISReportFxn.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebGlobal)
        If (String.IsNullOrEmpty(sPathWebGlobal)) Then
            sPathWebGlobal = HttpContext.Current.Request.Url.Scheme + "://" & HttpContext.Current.Request.Url.Authority & HttpContext.Current.Request.ApplicationPath.TrimEnd("/") & "/"
        End If
        Message.Body &= "<br/>" & "<a href='" & sPathWebGlobal & "Reports/OpenReportFromMail.aspx?pRowID=" & strURepID & "'>Open Report in BuyerEase</a>"
        ' -------------------------------------------------------

        ' --- Add Attachments -----------------------------------
        Dim MailAttachments As System.Net.Mail.Attachment
        MailAttachments = New System.Net.Mail.Attachment(strRepName)
        Message.Attachments.Add(MailAttachments)
        MailAttachments = Nothing
        RepPDfView.rptObject.Close()
        RepPDfView.rptObject.Dispose()
        ' -------------------------------------------------------
        ' ======================================================================
        'Email Log File-10June2015(DK)
        FrontObject.EmailSendingLog(1, strURepID, Trim(dtReport.Rows(intReportLoop).Item("RepName")), strEmail, Trim(dtReport.Rows(intReportLoop).Item("RepName")), "", "", "", "", "", "", 1, strRepName, "")

        Return True
    End Function
#End Region

#Region " Generate Report - To be taken to DT2HTML.aspx.vb"
    Private Function MakeReportFile(ByVal strURepID As String) As String
        Dim strRepFileName, strGenID, strTemp(), strMainID, strReportString As String

        strRepFileName = ""
        strReportString = SetRepConfigVars(dtReport.Rows(intReportLoop))

        GetUserConfig()
        RepFxn = New ReportFxn(Common, strURepID, strReportString, Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), dtUserColumnHdr)
        RepPDfView = New PDFReportFunction(Common, Trim(dtReport.Rows(intReportLoop).Item("RepID")), dtReport.Rows(intReportLoop).Item("ReportString"), "", 1)
        MISReportFxn = New MISReports(Common, Trim(dtReport.Rows(intReportLoop).Item("RepID")), "", _
            Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), strReportString, _
            dtReport.Rows(intReportLoop).Item("ReportText"), _
            dtReport.Rows(intReportLoop).Item("ReportFooter"), _
            Trim(dtReport.Rows(intReportLoop).Item("MoreCriteria")), _
            dtReport.Rows(intReportLoop).Item("pRowID"))

        ' -- Simulate From User --------------------------------------------------
        If Trim(dtReport.Rows(intReportLoop).Item("FromUserID")) <> "" Then
            RepFxn.SetUserValues(Trim(dtReport.Rows(intReportLoop).Item("FromUserID")))
            MISReportFxn.SetUserValues(Trim(dtReport.Rows(intReportLoop).Item("FromUserID")))
        End If

        ' -- Generate Report -----------------------------------------------------
        If Mid(Trim(dtReport.Rows(intReportLoop).Item("RepID")), 1, 3) = "GEN" Then
            strTemp = Mid(Trim(dtReport.Rows(intReportLoop).Item("RepID")), 4, 15).Split("|")
            If strTemp.Length < 2 Then ReDim Preserve strTemp(1)
            strGenID = strTemp(0) : strMainID = strTemp(1)
            dtNewReport = RepFxn.GeneralMasterListing(strGenID, strMainID)
            blnFilterApplicable = False
        ElseIf Mid(Trim(dtReport.Rows(intReportLoop).Item("RepID")), 1, 4) = "TEAM" Then
            strGenID = Mid(Trim(dtReport.Rows(intReportLoop).Item("RepID")), 5, 2)
            dtNewReport = RepFxn.TeamListing(strGenID)
            blnFilterApplicable = False
        ElseIf Mid(Trim(dtReport.Rows(intReportLoop).Item("RepID")), 1, 4) = "ASSO" Then ' Associate Listing
            strGenID = Mid(Trim(dtReport.Rows(intReportLoop).Item("RepID")), 5, 2)
            dtNewReport = RepFxn.AssociateListing(strGenID)
            blnFilterApplicable = True
        Else
            blnFilterApplicable = True
            Select Case Trim(dtReport.Rows(intReportLoop).Item("RepID"))
                Case "011"              ' Style Library Listing
                    dtNewReport = RepFxn.StyleLibraryListing011()

                Case "011T"              ' Style - Test Report Listing
                    dtNewReport = RepFxn.POTestReportForAStyle011T()

                Case "012045"              ' ALL PO Exception Reporting
                    ' dtNewReport = RepFxn.ExceptionReportingALLPO
                    dtNewReport = RepFxn.ExceptionReportingPO()

                Case "012047"              ' SR Exception Reporting
                    dtNewReport = RepFxn.ExceptionReportingSR()

                Case "012048"              ' Task to-do Exception Reporting
                    dtNewReport = RepFxn.ExceptionReportingTaskToDo()

                Case "212045"              ' ALL PO Exception Reporting
                    dtNewReport = RepFxn.ExceptionReportingALLPO

                Case "212047"              ' ALL SR Exception Reporting
                    dtNewReport = RepFxn.ExceptionReportingALLSR

                Case "016"              ' SR Listing
                    dtNewReport = RepFxn.SRListing016()

                Case "301069000"              ' EDI Listing
                    dtNewReport = RepFxn.EDIListing301069000("", "", "")

                Case "017", "017PO", "017IL"             ' PO Listing
                    dtNewReport = RepFxn.POListing017()

                Case "117", "117PO"              ' Purchase Order - Price Comparison
                    dtNewReport = RepFxn.POPriceListing117()
                    blnFilterApplicable = False

                Case "119", "119PO"         ' PO Test Report Status
                    dtNewReport = RepFxn.POTestReportListing119()

                Case "217", "217PO"             ' PO Tracking
                    dtNewReport = RepFxn.POTracking217()

                Case "217QA"              ' PO QA MIS
                    dtNewReport = RepFxn.POTracking217QA()

                Case "218"              ' pre Production
                    dtNewReport = RepFxn.POTracking218()

                Case "219", "219PO"         ' PO Modification Log
                    dtNewReport = RepFxn.POModificationLog219()

                Case "221"              ' Order Tracking For Caz
                    dtNewReport = RepFxn.POTracking221()

                Case "343", "344"              ' Production Status(343) & Procurement Status(344)
                    dtNewReport = RepFxn.Production_Procurement_Status()


                Case "317"              ' PO History
                    dtNewReport = RepFxn.POHistory317()

                Case "019"              ' POVsShipment Listing
                    dtNewReport = RepFxn.POvsShipmentListing()

                    '------------------------------------------------------------

                Case "STK076"              ' Stock Statement
                    dtNewReport = RepFxn.StockStatement076()
                    '------------------------------------------------------------
                Case "STK077"              ' Stock Statement - RM
                    dtNewReport = RepFxn.StockStatement077()

                Case "096"
                    dtNewReport = RepFxn.CommentLog096()


                Case "120", "120A"               ' QR Inspection Listing
                    If Trim(dtReport.Rows(intReportLoop).Item("RepID")) = "120A" Then
                        dtNewReport = RepFxn.QRInspectionListing120A()
                    Else
                        dtNewReport = RepFxn.QRInspectionListing120()
                    End If

                Case "220"              ' QR Inspection Calendar
                    dtNewReport = RepFxn.QRInspectionCalendar220()

                Case "021"              ' Invoice Listing
                    dtNewReport = RepFxn.InvoiceListing021()

                Case "022"              ' Payment Listing
                    dtNewReport = RepFxn.GeneratePaymentListing()

                Case "022C"             ' Commission Listing
                    dtNewReport = RepFxn.GenerateCommissionListing()

                Case "023"              ' Shipping Consolidation Listing
                    dtNewReport = RepFxn.VesselListing023()

                Case "025"              ' Claim Listing
                    dtNewReport = RepFxn.GenerateClaimListing()

                Case "DN01"              ' Debit Note Listing
                    dtNewReport = RepFxn.DebitNoteListingDN01()

                Case "0280"              ' PO Final (AWB) Consolidation Listing
                    dtNewReport = RepFxn.POVesselListing0280()

                Case "0282"              ' PO Initial Consolidation Listing
                    dtNewReport = RepFxn.POVesselListing0282()

                Case "127"              ' Compliance Audit Listing
                    dtNewReport = RepFxn.ComplianceAudit127("")

                Case "108"              ' Inspection Level Listing
                    dtNewReport = RepFxn.InspectionLevelListing()
                    blnFilterApplicable = False

                Case "109"              ' Quality Level Listing
                    dtNewReport = RepFxn.QualityLevelListing()
                    blnFilterApplicable = False

                Case "110"              ' Material Listing
                    dtNewReport = RepFxn.MaterialListing110("", "")
                    blnFilterApplicable = False

                Case "CUSTDEPT"              ' Customer Department Listing
                    dtNewReport = RepFxn.CustomerDepartmentListing()

                Case "USER"              ' User Master Report
                    dtNewReport = RepFxn.UserMasterListing()
                    blnFilterApplicable = False

                Case "MIS072"              ' PDF Report
                    strRepFileName = RepPDfView.POMIS(1)
                    blnFilterApplicable = False

                Case "MIS071"              ' PDF Report
                    strRepFileName = RepPDfView.POMIS(1)
                    blnFilterApplicable = False

                Case "VPO_01L", "VPO_11L", "VPO_31L", "VPO_36L"
                    dtNewReport = RepFxn.VPOListing(Trim(dtReport.Rows(intReportLoop).Item("RepID")).Substring(4, 2), False)

                Case "018POL"                   ' Product Offer Listing
                    dtNewReport = RepFxn.ProductOfferListing018()

                Case "MatAllocL"              ' Material Allocation For MRP
                    dtNewReport = RepFxn.MaterialAllocation()

            End Select
        End If

        If InStr("--MIS055--MIS083--MIS084--MIS076--MIS088--MIS022--MIS044--MIS054--MIS054PO--MIS074--MIS083--MIS077--MIS081--MIS084A--MIS084B--MIS084C--MIS084D--MIS084E" & _
                 "--MIS085--MIS217ITEM--MIS089--MIS219--MIS219N--MIS220--MIS230--MIS016--MIS017--MIS018--MIS018N--MIS020--MIS021--MIS061--MIS062--MISItemMst--MISASS0--MIS092" & _
                 "--MIS022C--MIS023C--MIS024C--MIS025C--MIS085--MIS068--MIS028--MIS070--MIS172--STK079--STK083--MIS_MRP01--MIS_MRP27--MIS_ENQ01--MISItemStatus--MIS_CashReq--MIS_MatLoss--MIS026C--MIS_CASHFLOWCOMP--MIS_CASHFLOWAGENT" & _
                 "--MISQVSPO--", "--" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "--") > 0 Then

            MISReportFxn.GenerateReport()
            strRepFileName = MISReportFxn.ReportFilePath & MISReportFxn.ReportFileName
            HasData = Val(dtReport.Rows(intReportLoop).Item("SendBlankMail")) > 0 OrElse MISReportFxn.Status <> MISReports.enumStatus.NoData

        ElseIf InStr("--MIS071--MIS072--", "--" & Trim(dtReport.Rows(intReportLoop).Item("RepID") & "--")) = 0 Then
            blnFieldPickerApplicable = FrontObject.RetrieveInfo("sysRepConfig", "RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' ", "Count(*)") > 0
            '' If blnFieldPickerApplicable Then GetUserConfig()
            strRepFileName = MakeFile()
            HasData = Val(dtReport.Rows(intReportLoop).Item("SendBlankMail")) > 0 OrElse dtNewReport.Rows.Count > 0
        End If
        Return strRepFileName
    End Function
    Private Function SetRepConfigVars(ByVal dr0 As DataRow) As String
        Dim intLoop, intDays As Integer
        Dim arr0ParamStr() As String
        Dim blnDateCVaption As Boolean


        SetRepConfigVars = ""
        arr0ParamStr = Split(dtReport.Rows(intReportLoop).Item("ReportString"), "|")
        intDays = DateDiff(DateInterval.Day, dr0.Item("recDT"), Now)

        ' ----- Update Param String -----------------------------------
        For intLoop = 0 To arr0ParamStr.Length - 1
            If intLoop > 0 And intLoop < 4 Then
                blnDateCVaption = False
                If Trim(dtReport.Rows(intReportLoop).Item("DateCaptionValue")) <> "" Then
                    If Mid(dtReport.Rows(intReportLoop).Item("DateCaptionValue"), intLoop, 1) = "1" Then blnDateCVaption = True
                    If blnDateCVaption Then
                        arr0ParamStr(intLoop) = Common.DateCheck.ChangeDateFormat(arr0ParamStr(intLoop), dr0.Item("UserDtFormat"), intDtFormat, intDays)
                    End If
                End If
            End If
            SetRepConfigVars &= IIf(Trim(SetRepConfigVars) <> "", "|", "") & arr0ParamStr(intLoop)
        Next
        '------------------------------------------------------------
    End Function

#Region " Make File "
    Private Function MakeExcelFile() As String
        Dim strExcelFilePath, strExcelFileName As String

        ' -- Generate File Path & Name -------------------------------------------
        strExcelFilePath = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        'strExcelFileName = Replace(Replace(Replace(Trim(dtReport.Rows(intReportLoop).Item("RepName")), "\", "_"), "/", "_"), " ", "_") _
        '    & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
        strExcelFileName = Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "_" & Trim(dtReport.Rows(intReportLoop).Item("pRowID")) & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"

        ''If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strExcelFileName &= "x"
        ' ------------------------------------------------------------------------

        ' -- Generate Excel File using XML ---------------------------------------
        If Val(Common.CodeGenerationLogic.GetRulesNPolicies("79~02~12")) = 2 Then
            If blnFieldPickerApplicable Then
                Dim dt2XL As DtToHTML_Excel
                dt2XL = New DtToHTML_Excel(Common, Trim(dtReport.Rows(intReportLoop).Item("RepID")), Trim(dtReport.Rows(intReportLoop).Item("RepName")), _
                                            "", Trim(dtReport.Rows(intReportLoop).Item("ReportFooter")), dtNewReport.Select("", strOrderByString), MakeDT(), dtUserColumnHdr)
                dt2XL.MakeOpenXMLExcelFileWithFieldPicker(strExcelFilePath, strExcelFileName)

                'MakeXMLExcelFileWithFieldPicker(strExcelFilePath, strExcelFileName)
            Else
                MakeXMLExcelFileNoFieldPicker(strExcelFilePath, strExcelFileName)
            End If
            Return strExcelFilePath & strExcelFileName
        End If
        ' ------------------------------------------------------------------------

        Dim sFile As New SaveFile(Common)
        Dim LogingToken As IntPtr = sFile.JustLogMein(Common.DBValues("ServerUserName"), Common.DBValues("ServerPassword"), Common.DBValues("ServerDomain"))
        ' -- Create a blank Excel File -------------------------------------------
        Dim ExcelObj As New Excel.Application
        Dim xVal As String
        Dim wb, ws As Object
        wb = ExcelObj.Workbooks.Open(Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\template.xls")
        '' wb = ExcelObj.Workbooks.Add
        ws = wb.Worksheets(1)
        '
        'sFile.SaveFile(wb, strExcelFileName)
        xVal = sFile.SaveExcelFile(wb, Common.DBValues("ServerUserName"), Common.DBValues("ServerPassword"), Common.DBValues("ServerDomain"), strExcelFileName)
        '' ------------------------------------------------------------------------
        'Response.Write(xVal)

        ' '' -- Generate Excel File -------------------------------------------------
        Dim wbook As Excel.Workbook
        wbook = ExcelObj.Workbooks.Open(strExcelFilePath & strExcelFileName)
        If blnFieldPickerApplicable Then
            MakeExcelWorkFileWithFieldPicker(wbook)
        Else
            MakeExcelWorkFileNoFieldPicker(wbook)
        End If

        wbook.Save()
        wbook.Close()
        sFile.JustLogMeOut(LogingToken)


        ' '' ------------------------------------------------------------------------
        'Try
        '    ' -- Set Page ------------------------------------------------------------
        '    With wbook.Application.ActiveSheet.PageSetup
        '        .PrintTitleRows = "$1:$1"
        '        .PrintTitleColumns = ""
        '    End With

        '    wbook.Application.ActiveSheet.PageSetup.PrintArea = ""
        '    With wbook.Application.ActiveSheet.PageSetup
        '        .LeftHeader = "&""Arial""&12" & strReportName
        '        .CenterHeader = ""
        '        .RightHeader = ""
        '        .LeftFooter = "Prepared by: " & Trim(CommonFxn.User.Name)
        '        .CenterFooter = "Page: &P of &N"
        '        .RightFooter = "Date: &D"
        '        .LeftMargin = wbook.Application.InchesToPoints(0.25)
        '        .RightMargin = wbook.Application.InchesToPoints(0.25)
        '        .TopMargin = wbook.Application.InchesToPoints(0.75)
        '        .BottomMargin = wbook.Application.InchesToPoints(0.75)
        '        .HeaderMargin = wbook.Application.InchesToPoints(0.5)
        '        .FooterMargin = wbook.Application.InchesToPoints(0.5)
        '        .PrintHeadings = False
        '        .PrintGridlines = True
        '        '.PrintComments = wbook.xlPrintNoComments
        '        '.PrintQuality = 96
        '        '.CenterHorizontally = False
        '        '.CenterVertically = False
        '        .Orientation = 2        ' xlLandscape
        '        '.Draft = False

        '        '   Error - 2, 4, 6
        '        '.PaperSize = 3      ' wbook.Application.xlPaperTabloid
        '        '.PaperSize = 5      ' wbook.Application.xlPaperLegal
        '        '.PaperSize = 7      ' wbook.Application.xlPaperExecutive
        '        '.PaperSize = 9      ' wbook.Application.xlPaperA4
        '        '.PaperSize = 8      ' wbook.Application.xlPaperA3

        '        '.FirstPageNumber = xlAutomatic
        '        '.Order = xlDownThenOver
        '        '.BlackAndWhite = False
        '        '.Zoom = 100
        '        '.PrintErrors = xlPrintErrorsDisplayed
        '    End With
        '    ' ------------------------------------------------------------------------
        'Catch ex As Exception
        '    Response.Write(ex.Message)
        'End Try
        'wbook.Save()
        'wbook.Close()
        'sFile.JustLogMeOut(LogingToken)
        Return strExcelFilePath & strExcelFileName
        'Return strExcelFileName
    End Function

    Private Sub MakeXMLExcelFileWithFieldPicker(ByVal strExcelFilePath As String, ByVal strExcelFileName As String)
        Dim sFileContent As New StringBuilder
        Dim iRowLoop, iColLoop As Integer
        Dim vColindex As Integer = 1
        iRowLoop = 0
        iColLoop = 0

        ' -- Populate Column Headings --------------------------------------------

        sFileContent = CommonXML.StartWorkbook(sFileContent, "", Common.User.Name)
        sFileContent = CommonXML.BuildFormatDictionary(sFileContent, 1, 0)
        sFileContent = CommonXML.StartWorksheet(sFileContent, "", "")
        sFileContent = CommonXML.SetColumnsWidth(sFileContent, True, "25.25", "1")

        sFileContent = CommonXML.StartRows(sFileContent, 78.75)
        sFileContent = CommonXML.AddCell(sFileContent, vColindex, "Sr. No.", "", "", "H1", 0)
        vColindex += 1
        For iColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            sFileContent = CommonXML.AddCell(sFileContent, vColindex, dtUserColumnHdr.Rows(iColLoop).Item("ColumnName").ToString().Trim(), "", "", "H1", 0)
            vColindex += 1
        Next
        sFileContent = CommonXML.EndRow(sFileContent)

        ' ------------------------------------------------------------------------

        ' -- Populate Data -------------------------------------------------------

        vColindex = 1

        For iRowLoop = 0 To dtNewReport.Rows.Count - 1
            vColindex = 1
            sFileContent = CommonXML.StartRows(sFileContent, 78.75)
            sFileContent = CommonXML.AddCell(sFileContent, vColindex, iRowLoop + 1, "", "", "W1", 0)
            vColindex += 1
            For iColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                sFileContent = CommonXML.AddCell(sFileContent, vColindex, dtNewReport.Rows(iRowLoop)(dtUserColumnHdr.Rows(iColLoop).Item("FieldName")).ToString(), dtUserColumnHdr.Rows(iColLoop).Item("FieldType").ToString().Trim(), "", "W1", 0)
                vColindex += 1
            Next
            sFileContent = CommonXML.EndRow(sFileContent)
        Next

        ' -- Populate Footer --------------------------------------------

        Dim iColumnloopCount As Integer = 1
        If Trim(Common.User.Name) <> "" Then
            sFileContent = CommonXML.StartRows(sFileContent, 0)
            sFileContent = CommonXML.AddCell(sFileContent, iColumnloopCount, "Prepared by " & Trim(Common.User.Name), "", "", "W1", dtUserColumnHdr.Rows.Count)
            sFileContent = CommonXML.EndRow(sFileContent)
        End If
        ' ------------------------------------------------------------------------------------

        sFileContent = CommonXML.EndWorkSheet(sFileContent, True, 1, 1)
        sFileContent = CommonXML.EndWorkbook(sFileContent)

        CommonXML.CreateXMLFile(strExcelFileName, strExcelFilePath, sFileContent.ToString())

    End Sub
    Private Sub MakeXMLExcelFileNoFieldPicker(ByVal strExcelFilePath As String, ByVal strExcelFileName As String)
        Dim strValue As String
        Dim intColLoop, intRowLoop, intRowLoopCount, intColLoopCount As Integer
        Dim sFileContent As New StringBuilder
        Dim vColindex As Integer = 1

        sFileContent = CommonXML.StartWorkbook(sFileContent, "", Common.User.Name)
        sFileContent = CommonXML.BuildFormatDictionary(sFileContent, 1, 0)
        sFileContent = CommonXML.StartWorksheet(sFileContent, "", "")
        sFileContent = CommonXML.SetColumnsWidth(sFileContent, True, "25.25", "1")

        sFileContent = CommonXML.StartRows(sFileContent, 78.75)

        ' -- Populate Column Headings --------------------------------------------
        For intColLoop = 0 To dtReport.Columns.Count - 1
            If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                'wbook.Application.Cells(1, intColLoopCount + 1) = Replace(dtReport.Columns(intColLoop).Caption, "_", " ")
                sFileContent = CommonXML.AddCell(sFileContent, vColindex, Replace(dtReport.Columns(intColLoop).Caption, "_", " "), "", "", "W1", 0)
                vColindex += 1
            End If
        Next

        sFileContent = CommonXML.EndRow(sFileContent)
        ' ------------------------------------------------------------------------

        ' -- Populate Data -------------------------------------------------------

        vColindex = 1

        For intRowLoop = 0 To dtReport.Rows.Count - 1
            vColindex = 1
            sFileContent = CommonXML.StartRows(sFileContent, 78.75)
            'sFileContent = CommonXML.AddCell(sFileContent, vColindex, intRowLoop + 1, "", "", "W1", 0)
            vColindex += 1
            For intColLoop = 0 To dtReport.Columns.Count - 1
                If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                    If IsDBNull(dtReport.Rows(intRowLoop).Item(intColLoop)) Then
                        strValue = ""
                    ElseIf UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) = "SNO" Then
                        strValue = Format(intRowLoopCount - 1, "0")
                    ElseIf InStr(Common.dateDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                        strValue = Common.DateCheck.DateToString(dtReport.Rows(intRowLoop).Item(intColLoop), intDtFormat, True)
                    ElseIf InStr(Common.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                        strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0")
                    ElseIf InStr(Common.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                        strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0.00")
                    Else
                        strValue = dtReport.Rows(intRowLoop).Item(intColLoop)
                    End If

                    sFileContent = CommonXML.AddCell(sFileContent, vColindex, Replace(Replace(strValue, Chr(10), ""), Chr(13), " "), "", "", "W1", 0)
                    vColindex += 1
                End If
            Next
            sFileContent = CommonXML.EndRow(sFileContent)
        Next

        ' -- Populate Footer --------------------------------------------

        Dim iColumnloopCount As Integer = 1
        If Trim(Common.User.Name) <> "" Then
            sFileContent = CommonXML.StartRows(sFileContent, 0)
            sFileContent = CommonXML.AddCell(sFileContent, iColumnloopCount, "Prepared by " & Trim(Common.User.Name), "", "", "W1", dtUserColumnHdr.Rows.Count)
            sFileContent = CommonXML.EndRow(sFileContent)
        End If

        ' ------------------------------------------------------------------------------------

        sFileContent = CommonXML.EndWorkSheet(sFileContent, True, 1, 1)
        sFileContent = CommonXML.EndWorkbook(sFileContent)

        CommonXML.CreateXMLFile(strExcelFileName, strExcelFilePath, sFileContent.ToString())

        ' ------------------------------------------------------------------------


        'wbook.Application.Range("A1:" & FrontObject.GetCharSequence(intColLoopCount) & "1").Select()
        'With wbook.Application.Selection
        '    .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
        '    .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
        '    .WrapText = True
        'End With
        'With wbook.Application.Selection.Font
        '    .Name = "Arial" : .FontStyle = "Bold" : .Size = 9
        '    .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
        'End With
        ' ------------------------------------------------------------------------

        '' -- Populate Data -------------------------------------------------------
        'intRowLoopCount = 2
        'For intRowLoop = 0 To dtReport.Rows.Count - 1
        '    intColLoopCount = 0 : strValue = ""
        '    For intColLoop = 0 To dtReport.Columns.Count - 1
        '        If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
        '            If IsDBNull(dtReport.Rows(intRowLoop).Item(intColLoop)) Then
        '                strValue = ""
        '            ElseIf UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) = "SNO" Then
        '                strValue = Format(intRowLoopCount - 1, "0")
        '            ElseIf InStr(Common.dateDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
        '                strValue = Common.DateCheck.DateToString(dtReport.Rows(intRowLoop).Item(intColLoop), intDtFormat, True)
        '            ElseIf InStr(Common.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
        '                strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0")
        '            ElseIf InStr(Common.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
        '                strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0.00")
        '            Else
        '                strValue = dtReport.Rows(intRowLoop).Item(intColLoop)
        '            End If

        '            wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = Replace(Replace(strValue, Chr(10), ""), Chr(13), " ")
        '            intColLoopCount += 1
        '        End If
        '    Next

        '    intRowLoopCount += 1
        'Next

        'wbook.Application.Range("A2:" & FrontObject.GetCharSequence(intColLoopCount) & intRowLoopCount).Select()
        'With wbook.Application.Selection.Font
        '    .Name = "Arial" : .Size = 9
        '    .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
        'End With

        'With wbook.Application.Selection
        '    .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
        '    .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
        '    .WrapText = True
        'End With
        'wbook.Application.Range("A1:A1").Select()
        ' ------------------------------------------------------------------------

    End Sub

    Private Sub MakeExcelWorkFileWithFieldPicker(ByRef wbook As Excel.Workbook)
        Dim strValue As String
        Dim ws1 As Excel.Worksheet


        Dim intColLoop, intRowLoop, intRowLoopCount, intColLoopCount As Integer
        Dim dr() As DataRow

        ' -- Populate Column Headings --------------------------------------------
        intColLoopCount = 0
        For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            wbook.Application.Cells(1, intColLoopCount + 1) = Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
            intColLoopCount += 1
        Next

        wbook.Application.Range("A1:" & FrontObject.GetCharSequence(intColLoopCount) & "1").Select()
        With wbook.Application.Selection
            .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
            .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
            .WrapText = True
        End With
        With wbook.Application.Selection.Font
            .Name = "Arial" : .FontStyle = "Bold" : .Size = 9
            .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
        End With
        ' ------------------------------------------------------------------------

        ' -- Populate Data -------------------------------------------------------
        intRowLoopCount = 2
        'Changes by ashish
        dr = dtNewReport.Select("", strOrderByString)
        ' dr = dtReport.Select("", strOrderByString)

        For intRowLoop = 0 To dr.Length - 1
            intColLoopCount = 0 : strValue = ""
            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                If dtUserColumnHdr.Rows(intColLoop).Item("FieldType") = "I" Then
                    strValue = GetCellValueString(dr(intRowLoop), dtUserColumnHdr.Rows(intColLoop))
                    If strValue <> "" Then
                        ws1 = wbook.Worksheets(1)
                        ws1.Activate()
                        ws1.Cells(intRowLoopCount, intColLoopCount + 1).select()
                        Try
                            ws1.Pictures.Insert(strValue).Select()
                            ws1.Application.Selection.ShapeRange.ScaleWidth(0.35, 0, 0)
                            ws1.Application.Selection.ShapeRange.ScaleHeight(0.35, 0, 0)

                        Catch ex As Exception
                            strValue = "Error: " & ex.Message
                            wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = Replace(Replace(strValue, Chr(10), ""), Chr(13), " ")
                        End Try
                    Else
                        wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = ""
                    End If
                Else
                    strValue = GetCellValueString(dr(intRowLoop), dtUserColumnHdr.Rows(intColLoop))
                    wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = Replace(Replace(strValue, Chr(10), ""), Chr(13), " ")
                End If
                intColLoopCount += 1
            Next

            intRowLoopCount += 1
        Next

        wbook.Application.Range("A2:" & FrontObject.GetCharSequence(intColLoopCount) & intRowLoopCount).Select()
        With wbook.Application.Selection.Font
            .Name = "Arial" : .Size = 9
            .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
        End With

        'With wbook.Application.Selection
        '    .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
        '    .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
        '    .WrapText = True
        'End With
        For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            wbook.Application.Range(FrontObject.GetCharSequence(intColLoop + 1) & "2:" & FrontObject.GetCharSequence(intColLoop + 1) & intRowLoopCount).Select()
            With wbook.Application.Selection
                .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
                .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
                .WrapText = dtUserColumnHdr.Rows(intColLoop).Item("FieldWrap") = 1
                If dtUserColumnHdr.Rows(intColLoop).Item("FieldWidth") > 0 Then .ColumnWidth = dtUserColumnHdr.Rows(intColLoop).Item("FieldWidth")
            End With
        Next
        wbook.Application.Range("A1:A1").Select()
        ' ------------------------------------------------------------------------

    End Sub

    Private Sub MakeExcelWorkFileNoFieldPicker(ByRef wbook As Excel.Workbook)
        Dim strValue As String
        Dim intColLoop, intRowLoop, intRowLoopCount, intColLoopCount As Integer

        ' -- Populate Column Headings --------------------------------------------
        intColLoopCount = 0
        For intColLoop = 0 To dtReport.Columns.Count - 1
            If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                wbook.Application.Cells(1, intColLoopCount + 1) = Replace(dtReport.Columns(intColLoop).Caption, "_", " ")
                intColLoopCount += 1
            End If
        Next

        wbook.Application.Range("A1:" & FrontObject.GetCharSequence(intColLoopCount) & "1").Select()
        With wbook.Application.Selection
            .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
            .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
            .WrapText = True
        End With
        With wbook.Application.Selection.Font
            .Name = "Arial" : .FontStyle = "Bold" : .Size = 9
            .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
        End With
        ' ------------------------------------------------------------------------

        ' -- Populate Data -------------------------------------------------------
        intRowLoopCount = 2
        For intRowLoop = 0 To dtReport.Rows.Count - 1
            intColLoopCount = 0 : strValue = ""
            For intColLoop = 0 To dtReport.Columns.Count - 1
                If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                    If IsDBNull(dtReport.Rows(intRowLoop).Item(intColLoop)) Then
                        strValue = ""
                    ElseIf UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) = "SNO" Then
                        strValue = Format(intRowLoopCount - 1, "0")
                    ElseIf InStr(Common.dateDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                        strValue = Common.DateCheck.DateToString(dtReport.Rows(intRowLoop).Item(intColLoop), intDtFormat, True)
                    ElseIf InStr(Common.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                        strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0")
                    ElseIf InStr(Common.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                        strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0.00")
                    Else
                        strValue = dtReport.Rows(intRowLoop).Item(intColLoop)
                    End If

                    wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = Replace(Replace(strValue, Chr(10), ""), Chr(13), " ")
                    intColLoopCount += 1
                End If
            Next

            intRowLoopCount += 1
        Next

        wbook.Application.Range("A2:" & FrontObject.GetCharSequence(intColLoopCount) & intRowLoopCount).Select()
        With wbook.Application.Selection.Font
            .Name = "Arial" : .Size = 9
            .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
        End With

        With wbook.Application.Selection
            .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
            .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
            .WrapText = True
        End With
        wbook.Application.Range("A1:A1").Select()
        ' ------------------------------------------------------------------------

    End Sub
    Private Function MakeFile() As String
        If Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 8 And Val(Common.CodeGenerationLogic.GetRulesNPolicies("79~02~12")) <> 1 Then Return MakeExcelFile()

        Dim strPath, strFile As String
        strPath = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        ' strFile = Replace(Replace(Trim(dtReport.Rows(intReportLoop).Item("RepName")), "\", "_"), "/", "_") & "_" & Format(Now, "yyyyMMddhhmmss")
        strFile = Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "_" & Trim(dtReport.Rows(intReportLoop).Item("pRowID")) & "_" & Format(Now, "yyyyMMddhhmmss")
        If Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 6 Or Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 9 Then
            strFile &= IIf(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 9, ".doc", ".xls")
            ''If Val(Common.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strFile &= "x"
        ElseIf Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 10 Then
            strFile &= ".xml"
        Else : strFile &= ".html"
        End If

        '  Open a File Stream
        fw = System.IO.File.CreateText(strPath & strFile)

        If Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) <> 6 Then
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "<html><title>" & Trim(dtReport.Rows(intReportLoop).Item("RepName")) & "</title><HEAD>")
            WriteStyles()
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "</head><body style='margin-left:0;margin-right:0;margin-top:0;margin-bottom:0'>")

            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "<table cellSpacing='0' cellPadding='1' border='0' width='100%'>")
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "<tr class='GroupHead' height='22'>")
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "<td colspan='2' valign='bottom' align='left' nowrap>&nbsp;" & Trim(dtReport.Rows(intReportLoop).Item("RepName")) & "&nbsp;</td>")
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "</table>")
        End If

        FormatReport(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")))
        If Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) <> 6 Then PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "</body></html>")
        fw.Close()
        Return strPath & strFile
    End Function

    Private Sub WriteStyles()

        fw.WriteLine("<style>")

        fw.WriteLine("BODY {")
        fw.WriteLine("BACKGROUND-COLOR: white;")
        fw.WriteLine("FONT-FAMILY: Verdana, Helvetica, sans-serif;")
        fw.WriteLine("FONT-SIZE: 11px;")
        fw.WriteLine("FONT-WEIGHT: normal;")
        fw.WriteLine("LETTER-SPACING: normal;")
        fw.WriteLine("TEXT-TRANSFORM: none;")
        fw.WriteLine("WORD-SPACING) : normal;")
        fw.WriteLine("}")

        fw.WriteLine("TD {")
        fw.WriteLine("font-size: x-small; ")
        fw.WriteLine("font-family: Verdana, Arial; ")
        fw.WriteLine("text-decoration: none; ")
        fw.WriteLine("}")

        fw.WriteLine(" .GroupHead {")
        fw.WriteLine("background-color:#26966c;")
        fw.WriteLine("color:white;")
        fw.WriteLine("font-family: Verdana, Arial, Helvetica, sans-serif;")
        fw.WriteLine("font-size: 11px;")
        fw.WriteLine("font-weight: bold;")
        fw.WriteLine("}")

        fw.WriteLine(".questions {")
        fw.WriteLine("color:#333333;")
        fw.WriteLine("text-decoration:none;")
        fw.WriteLine("font-size:11px;")
        fw.WriteLine("}")

        fw.WriteLine(" .silver {")
        fw.WriteLine("background-color:#e2e2e2;")
        fw.WriteLine("}")

        fw.WriteLine(" .Bold {")
        fw.WriteLine("font-weight:bold;")
        fw.WriteLine("}")
        '    XXSmall
        fw.WriteLine(".XXSmall {")
        fw.WriteLine("font-size:xx-small;")
        fw.WriteLine("}")

        fw.WriteLine(".BorderLeftWhite {")
        fw.WriteLine("border-left: white 1px solid;")
        fw.WriteLine("}")

        fw.WriteLine(".BorderLeft {")
        fw.WriteLine("border-left: #e2e2e2 1px solid;")
        fw.WriteLine("}")

        fw.WriteLine(".BorderRightWhite {")
        fw.WriteLine("border-right: white 1px solid;")
        fw.WriteLine("}")

        fw.WriteLine(".BorderRight {")
        fw.WriteLine("border-right: #e2e2e2 1px solid;")
        fw.WriteLine("}")

        fw.WriteLine(".BorderTop {")
        fw.WriteLine("border-Top: #e2e2e2 1px solid;")
        fw.WriteLine("}")

        fw.WriteLine(".BorderBottom {")
        fw.WriteLine("border-Bottom: #e2e2e2 1px solid;")
        fw.WriteLine("}")

        fw.WriteLine("</style>")

    End Sub
#End Region

#Region " Format & Display Report "
    Public Sub FormatReport(Optional ByVal intReportMode As Integer = 0)
        Dim intLoop As Int16
        Dim strSelValue, strPeriod As String
        strPeriod = ""

        strSelValue = ""


        If Trim(Replace(dtReport.Rows(intReportLoop).Item("ReportText"), "|", "")) <> "" Then
            strSelValue &= "Selection Criteria: " & Replace(Trim(Replace(Replace(Replace(Trim(dtReport.Rows(intReportLoop).Item("ReportText")), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "")), "|", ",")
            For intLoop = 0 To 9
                strSelValue = Replace(Replace(Replace(Replace(Trim(strSelValue), ",,", ","), ",,", ","), ",,", ","), ",,", ",")
            Next
        End If
        strSelValue &= " As on " & Format(Now, "MMM/dd/yyyy hh:mm tt") & " "

        If intReportMode <> 6 And Trim(strSelValue) <> "" Then      ' Not CSV
            '  PutValue(intReportMode, "<div name='divPage' id='divPage' style='OVERFLOW: auto; width: 100%; height: 720px'>")
            PutValue(intReportMode, "<table cellSpacing='0' cellPadding='1' border='0'>")
            PutValue(intReportMode, "<tr>")
            '-----------------------------------------------------------------------
            If strPeriod <> "" Then
                PutValue(intReportMode, "<td valign='bottom' align='Left' class='questions'>" & strPeriod & "&nbsp;</td><td valign='bottom' align='Right' class='questions BOLD'>( Amount in US$ )</td></tr><tr>")
            End If
            '----------------------------------------------------------------------
            PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions'>" & strSelValue & "&nbsp;</td>")
            PutValue(intReportMode, "</tr>")
            PutValue(intReportMode, "</table>")
        End If


        If blnFieldPickerApplicable Then
            FormatReportWithFieldPicker(intReportMode)
        Else
            FormatReportNoFieldPicker(intReportMode)
        End If

        ' Report Footer
        If Trim(dtReport.Rows(intReportLoop).Item("ReportFooter")) <> "" Then
            If intReportMode = 6 Then   'CSV
                PutValue(intReportMode, Replace(Trim(dtReport.Rows(intReportLoop).Item("ReportFooter")), vbTab, " "))
            Else ' Not CSV 
                PutValue(intReportMode, "<TABLE cellSpacing='0' cellPadding='1' border='0'>")
                PutValue(intReportMode, "<tr>")
                PutValue(intReportMode, "<td valign='bottom' class='BorderTopSilver BorderLeft BorderRight BorderBottom questions' align='Left'>")
                PutValue(intReportMode, Replace(Replace(Replace(Trim(Trim(dtReport.Rows(intReportLoop).Item("ReportFooter"))), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "") & "&nbsp;")
                PutValue(intReportMode, "</td></td></table>")
            End If
        End If

        BuildSelectionCriteria()
    End Sub
    Private Sub BuildSelectionCriteria()
        Dim strSelCriteria As String

        strSelCriteria = Trim(dtReport.Rows(intReportLoop).Item("ReportText"))
        If Trim(dtReport.Rows(intReportLoop).Item("RepID")) <> "" And Trim(dtReport.Rows(intReportLoop).Item("ReportText")) <> "" And dtReport.Rows(intReportLoop).Item("AttachmentType") <> 6 Then
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "<TABLE cellSpacing='0' cellPadding='1' border='0'>")
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "<tr>")
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "<td valign='bottom' class='BorderTopSilver BorderLeft BorderRight BorderBottom questions' align='Left'>")
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), Replace(Replace(Replace(Trim(strSelCriteria), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "") & "&nbsp;")
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "</td></td></table>")

        End If

        If InStr("--6--8--10--", "-" & Format(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), strSelCriteria)
        End If
    End Sub
#Region " Get & Save User Config "
    Private Sub GetUserConfig()
        'If Not blnFieldPickerApplicable Then Exit Sub

        'Dim intLoop, intColLoop As Integer
        'Dim DataSet As DataSet
        'Dim strSql, strView As String
        'Dim blnUserConfig, blnTna As Boolean

        'If Trim(dtReport.Rows(intReportLoop).Item("pRowID")) <> "" Then
        '    blnUserConfig = RepFxn.RetrieveInfo("userRepColumn", "RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' And URepID = '" & Trim(dtReport.Rows(intReportLoop).Item("pRowID")) & "' ", "Count(*)") > 0
        '    'ElseIf Trim(Trim(dtReport.Rows(intReportLoop).Item("pRowID")) ) = "" And Trim(dtReport.Rows(intReportLoop).Item("RepID"))  = "MIS083" Then
        '    '   blnUserConfig = RepFxn.RetrieveInfo("userRepConfig", "RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID"))  & "' And UserID = 'DEL0MIS083' ", "Count(*)") > 0
        'ElseIf (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "MIS082") Or (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "MIS083") Then '[Pooja][26/May/2007]
        '    blnUserConfig = RepFxn.RetrieveInfo("UserRepConfigPO", "RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' And UserID = 'DEL0MIS082' ", "Count(*)") > 0
        'ElseIf (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "ADMDA1") Then
        '    blnUserConfig = RepFxn.RetrieveInfo("userRepConfigPO", "RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' And UserID = '" & Common.User.ID & "' ", "Count(*)") > 0
        'Else
        '    blnUserConfig = RepFxn.RetrieveInfo("userRepConfig", "RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' And UserID = '" & Common.User.ID & "' ", "Count(*)") > 0
        'End If

        'If Trim(dtReport.Rows(intReportLoop).Item("RepID")) = "217" Then               ' PO Tracking
        '    strView = "(Select RepID, ColumnNo, ColumnName, " & _
        '        " FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap " & _
        '        " From sysRepConfig Where RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~01' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Target Date' As ColumnName, " & _
        '        " 'StartTGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '        " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3) " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~02' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Target Date' As ColumnName, " & _
        '        " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~11' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Actual Date' As ColumnName, " & _
        '        " 'StartAct_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '        " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3)" & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~12' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Actual Date' As ColumnName, " & _
        '        " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~13' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
        '        " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap " & _
        '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
        '        " ) "
        '    '" Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName, " & _
        '    '" 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '    '" From GenMst Where GenID = '045' And recEnable = 1 " & _
        '    '" " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
        '    '"                Union                              " & _
        '    '" Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName, " & _
        '    '" 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '    '" From GenMst Where GenID = '045' And recEnable = 1 " & _
        '    '" " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
        '    '" ) "
        'ElseIf Trim(dtReport.Rows(intReportLoop).Item("RepID")) = "217QA" Then        ' PO QA MIS
        '    strQry = strQry & "           " & Chr(253) & "            " & _
        '            " Select sys.RepID, sys.ColumnNo, sys.ColumnName, " & _
        '            " ISNULL(us.SeqNo,9999) As SeqNo, ISNULL(us.OrderBySeq,0) as OrderBySeq " & _
        '            " From " & _
        '            "(Select RepID, ColumnNo, ColumnName " & _
        '            " From sysRepConfig Where RepID = '" & dtReport.Rows(intReportLoop).Item("RepID") & "' " & _
        '            "                Union                              " & _
        '            " Select '" & dtReport.Rows(intReportLoop).Item("RepID") & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName " & _
        '            " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '            "                Union                              " & _
        '            " Select '" & dtReport.Rows(intReportLoop).Item("RepID") & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName " & _
        '            " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '            "                Union                              " & _
        '            " Select '" & dtReport.Rows(intReportLoop).Item("RepID") & "' As RepID, '011~'+pGenRowID+'~6' As ColumnNo, MainDescr +' - Days' As ColumnName " & _
        '            " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '            "                Union                              " & _
        '            " Select '" & dtReport.Rows(intReportLoop).Item("RepID") & "' As RepID, '011~'+pGenRowID+'~7' As ColumnNo, MainDescr +' - Completion & Timeliness' As ColumnName " & _
        '            " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '            " ) sys " & _
        '            " Left Join UserRepColumn us on us.URepID = '" & dtReport.Rows(intReportLoop).Item("RepID") & "' " & _
        '            "               And us.RepID = sys.RepID and us.ColumnNo = sys.ColumnNo " & _
        '            "               /* And us.UserID = '" & Common.User.ID & "' */ " & _
        '            " Where sys.RepID = '" & dtReport.Rows(intReportLoop).Item("RepID") & "' " & _
        '            " Order by SeqNo Asc, sys.ColumnNo Asc, sys.ColumnName Asc "
        'ElseIf Trim(dtReport.Rows(intReportLoop).Item("RepID")) = "317" Then               ' PO History
        '    strView = "(Select RepID, ColumnNo, ColumnName, " & _
        '        " FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap " & _
        '        " From sysRepConfig Where RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName, " & _
        '        " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName, " & _
        '        " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " "
        '    strSql = "Select pGenRowID,numval3 From GenMst " & _
        '            " Where GenID = '045' And recEnable = 1 Order by pGenRowID  "
        '    DataSet = Common.GetData(strSql)
        '    For intColLoop = 0 To DataSet.Tables(0).Rows.Count - 1
        '        If Left(DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID"), 3) = "SYS" Then
        '            strView &= "        Union                              " & _
        '                   " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "~3' As ColumnNo, MainDescr +' - Inspector Name' As ColumnName, " & _
        '                    " 'Inspector_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '                   " From GenMst Where GenID = '045' And recEnable = 1  And pGenRowID='" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "'" & _
        '                    " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " "
        '            strView &= "        Union                              " & _
        '                   " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "~4' As ColumnNo, MainDescr +' - AcceptedQuantity' As ColumnName, " & _
        '                    " 'AcceptedQuantity_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '                   " From GenMst Where GenID = '045' And recEnable = 1  And pGenRowID='" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "'" & _
        '                     " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " "
        '        ElseIf DataSet.Tables(0).Rows(intColLoop).Item("numval3") > 0 Then
        '            strView &= "        Union                              " & _
        '                 " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "~5' As ColumnNo, MainDescr +' - ExpiryDate' As ColumnName, " & _
        '                 " 'ExpiryDate_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '                 " From GenMst Where GenID = '045' And recEnable = 1  And pGenRowID='" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "'" & _
        '                 " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " "

        '        End If
        '    Next
        '    strView &= " ) "

        'ElseIf Trim(dtReport.Rows(intReportLoop).Item("RepID")) = "016" Then            ' Sample Tracking
        '    strView = "(Select RepID, ColumnNo, ColumnName, " & _
        '        " FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap " & _
        '        " From sysRepConfig Where RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '010~'+MainID+'~1' As ColumnNo, MainDescr As ColumnName, " & _
        '        " 'TSPC_'+MainID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap " & _
        '        " From sysData22 Where GenID = '12' " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName, " & _
        '        " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '        " From GenMst Where GenID = '047' And recEnable = 1 " & _
        '        " " & IIf(blnUserConfig, "", " And LocID = 'DEL' ") & " " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName, " & _
        '        " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '        " From GenMst Where GenID = '047' And recEnable = 1 " & _
        '        " " & IIf(blnUserConfig, "", " And LocID = 'DEL' ") & " " & _
        '        "                Union                              " & _
        '        " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~3' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
        '        " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap " & _
        '        " From GenMst Where GenID = '047' And recEnable = 1 " & _
        '        " " & IIf(blnUserConfig, "", " And LocID = 'DEL' ") & " " & _
        '        " ) "
        'ElseIf Trim(dtReport.Rows(intReportLoop).Item("RepID")) = "221" Then 'Order Tracking
        '    strView = "(Select RepID, ColumnNo, ColumnName, " & _
        '            " FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap " & _
        '            " From sysRepConfig Where RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' " & _
        '            "                Union                              " & _
        '            " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~01' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Target Date' As ColumnName, " & _
        '            " 'StartTGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '            " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3) " & _
        '            "                Union                              " & _
        '            " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~02' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Target Date' As ColumnName, " & _
        '            " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '            " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '            " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
        '            "                Union                              " & _
        '            " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~11' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Actual Date' As ColumnName, " & _
        '            " 'StartAct_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '            " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3)" & _
        '            "                Union                              " & _
        '            " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~12' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Actual Date' As ColumnName, " & _
        '            " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
        '            " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '            " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
        '            "                Union                              " & _
        '            " Select '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' As RepID, '011~'+pGenRowID+'~13' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
        '            " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap " & _
        '            " From GenMst Where GenID = '045' And recEnable = 1 " & _
        '            " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
        '            " ) "
        '    '========================================================================================================================================
        '    'Later TO Do TNA
        '    'ElseIf Trim(dtReport.Rows(intReportLoop).Item("RepID")) = "021" And blnTnA Then            ' Invoice Listing   'Pooja [15-Oct-2007] Purpose :Modification ,  Description : Showing Activities Fields   and Checking the TnA Rights
        '    '========================================================================================================================================
        'ElseIf (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "MIS082") Or (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "MIS083") Or (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "ADMDA1") Then   '[Pooja][26/May/2007]
        '    strView = "sysRepConfigPO "
        'Else
        '    strView = "sysRepConfig"
        'End If

        ''strSql = " Select sys.ColumnNo, sys.ColumnName, sys.FieldName, " & _
        ''    " sys.FieldType, sys.FieldPrecision, sys.FieldFormula, " & _
        ''    " ISNULL(us.SeqNo,9999) As SeqNo, ISNULL(us.OrderbySeq,0) " & _
        ''    " From " & strView & " sys " & _
        ''    " " & IIf(blnUserConfig, " Inner ", " Left ") & " Join userRepConfig us " & _
        ''    "           On us.RepID = sys.RepID " & _
        ''    "               And us.ColumnNo = sys.ColumnNo " & _
        ''    "               And us.UserID = '" & common.User.ID & "' " & _
        ''    " Where sys.RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID"))  & "' " & _
        ''    " Order by SeqNo Asc, sys.ColumnNo Asc, ColumnName Asc "

        ''strSql &= "         " & Chr(253) & "            " & _
        ''    " Select sys.FieldName " & _
        ''    " From " & strView & " sys   " & _
        ''    " Inner Join userRepConfig us on us.RepID = sys.RepID " & _
        ''    "               And us.ColumnNo = sys.ColumnNo " & _
        ''    "               And us.UserID = '" & common.User.ID & "' " & _
        ''    "               And us.OrderBySeq > 0 " & _
        ''    " Where sys.RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID"))  & "'" & _
        ''    " Order by OrderBySeq Asc "

        'strSql = " Select sys.ColumnNo, sys.ColumnName, sys.FieldName, " & _
        '    " sys.FieldType, sys.FieldPrecision, sys.FieldFormula, sys.FieldWidth, sys.FieldWrap, " & _
        '    " ISNULL(us.SeqNo,9999) As SeqNo, ISNULL(us.OrderbySeq,0) " & _
        '    " From " & strView & " sys "
        'If Trim(Trim(dtReport.Rows(intReportLoop).Item("pRowID"))) <> "" Then
        '    strSql &= " " & IIf(blnUserConfig, " Inner ", " Left ") & " Join userRepColumn us " & _
        '        "           On us.RepID = sys.RepID " & _
        '        "               And us.ColumnNo = sys.ColumnNo " & _
        '        "               And us.URepID = '" & Trim(dtReport.Rows(intReportLoop).Item("pRowID")) & "' "
        'ElseIf (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "MIS082") Or (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "MIS083") Then '[Pooja] [26/May/2007]
        '    strSql &= " " & IIf(blnUserConfig, " Inner ", " Left ") & " Join userRepConfigPO us " & _
        '            "           On us.RepID = sys.RepID " & _
        '            "           And us.ColumnNo = sys.ColumnNo " & _
        '            "           And us.UserID = 'DEL0MIS082' "

        'Else
        '    strSql &= " " & IIf(blnUserConfig, " Inner ", " Left ") & " Join userRepConfig us " & _
        '        "           On us.RepID = sys.RepID " & _
        '        "               And us.ColumnNo = sys.ColumnNo " & _
        '        "               And us.UserID = '" & Common.User.ID & "' "
        'End If
        'strSql &= " Where sys.RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' " & _
        '    " Order by SeqNo Asc, sys.ColumnNo Asc, ColumnName Asc "


        'strSql &= "         " & Chr(253) & "            " & _
        '                    " Select sys.FieldName " & _
        '                    " From " & strView & " sys   "

        'If Trim(Trim(dtReport.Rows(intReportLoop).Item("pRowID"))) <> "" Then
        '    strSql &= " Inner Join userRepColumn us on us.RepID = sys.RepID " & _
        '        "               And us.ColumnNo = sys.ColumnNo " & _
        '        "               And us.URepID = '" & Trim(dtReport.Rows(intReportLoop).Item("pRowID")) & "' " & _
        '        "               And us.OrderBySeq > 0 "
        '    'ElseIf (Trim(Trim(dtReport.Rows(intReportLoop).Item("pRowID")) ) = "") Then
        '    '    strSql &= " Inner Join userRepConfig us on us.RepID = sys.RepID " & _
        '    '        "               And us.ColumnNo = sys.ColumnNo " & _
        '    '        "               And us.UserID = 'DEL0MIS083'" & _
        '    '        "               And us.OrderBySeq > 0 "
        'ElseIf (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "MIS082") Or (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "MIS083") Then '[Pooja] [26/May/2007]
        '    strSql &= " Inner Join userRepConfigPO us on us.RepID = sys.RepID " & _
        '        "               And us.ColumnNo = sys.ColumnNo " & _
        '        "               And us.UserID = 'DEL0MIS082'" & _
        '        "               And us.OrderBySeq > 0 "
        'ElseIf (Trim(Trim(dtReport.Rows(intReportLoop).Item("RepID"))) = "ADMDA1") Then
        '    strSql &= " Inner Join userRepConfigPO us on us.RepID = sys.RepID " & _
        '         "               And us.ColumnNo = sys.ColumnNo " & _
        '         "               And us.UserID = '" & Common.User.ID & "' " & _
        '         "               And us.OrderBySeq > 0 "
        'Else
        '    strSql &= " Inner Join userRepConfig us on us.RepID = sys.RepID " & _
        '        "               And us.ColumnNo = sys.ColumnNo " & _
        '        "               And us.UserID = '" & Common.User.ID & "' " & _
        '        "               And us.OrderBySeq > 0 "
        'End If
        'strSql &= " Where sys.RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "'" & _
        '    " Order by OrderBySeq Asc "
        'ds = Common.GetData(strSql)
        'dtUserColumnHdr = ds.Tables(0)

        ''strOrderByString = ""
        ''For intLoop = 0 To ds.Tables(1).Rows.Count - 1
        ''    strOrderByString &= IIf(Trim(strOrderByString) = "", "", ",") _
        ''        & ds.Tables(1).Rows(intLoop).Item("FieldName")
        ''Next
        ''Changes By Ashish
        'strOrderByString = ""
        'For intLoop = 0 To ds.Tables(0).Rows.Count - 1
        '    strOrderByString &= IIf(Trim(strOrderByString) = "", "", ",") _
        '        & ds.Tables(0).Rows(intLoop).Item("FieldName")
        'Next
        'blnTna = Common.GetOption(Trim(Mid(strOptionID, 1, 6)) & "052")
        dtUserColumnHdr = FrontObject.GetUserColumn(Trim(dtReport.Rows(intReportLoop).Item("RepID")), strOrderByString, Trim(dtReport.Rows(intReportLoop).Item("pRowID")), strOptionID, , False)
    End Sub
    Private Sub SetRepConfig()
        Dim intColumnNo, intCount, intFieldPrecision As Integer
        Dim strQry, strFieldType As String

        strQry = " Update sysRepConfig set RepID = 'old" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "', recDt=getdate() " & _
            " where RepID = '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "' "
        Common.ExecuteQuery(strQry)

        intColumnNo = 0
        For intCount = 0 To dtReport.Columns.Count - 1
            If UCase(Mid(dtReport.Columns(intCount).ColumnName, 1, 3)) <> "_H_" Then
                intColumnNo += 1 : intFieldPrecision = 0
                If InStr(Common.dateDataTypes, "--" & LCase(dtReport.Columns(intCount).DataType.Name) & "--") > 0 Then
                    strFieldType = "D"
                ElseIf InStr(Common.intDataTypes, "--" & LCase(dtReport.Columns(intCount).DataType.Name) & "--") > 0 Then
                    strFieldType = "N"
                ElseIf InStr(Common.doubleDataTypes, "--" & LCase(dtReport.Columns(intCount).DataType.Name) & "--") > 0 Then
                    strFieldType = "N" : intFieldPrecision = 2
                Else
                    strFieldType = "C"
                End If
                strQry = " insert into sysRepConfig (RepID, ColumnNo, ColumnName, FieldName, FieldType, FieldPrecision, FieldFormula ) " & _
                    " Values ( '" & Trim(dtReport.Rows(intReportLoop).Item("RepID")) & "','" & Format(intColumnNo, "000") & "', " & _
                    " '" & Replace(Replace(dtReport.Columns(intCount).ColumnName, "'", "''"), "_", " ") & "', " & _
                    " '" & Replace(dtReport.Columns(intCount).ColumnName, "'", "''") & "', " & _
                    " '" & Replace(strFieldType, "'", "''") & "', " & _
                    " " & intFieldPrecision & ", 0 ) "
                Common.ExecuteQuery(strQry)
            End If
        Next
    End Sub
#End Region
    Private Sub FormatReportWithFieldPicker(ByVal intReportMode As Integer)
        Dim intColLoop, intRowLoop, intDisplayRowLoop, intSno As Integer
        Dim strValue As String
        Dim strRowString, strLastRowString, strTemp, strLastColumnValue(), arrParm() As String
        Dim dr(), dRow As DataRow
        Dim dblDTotal() As Double

        strValue = ""

        ReDim dblDTotal(dtUserColumnHdr.Rows.Count - 1), strLastColumnValue(dtUserColumnHdr.Rows.Count - 1)

        dr = dtNewReport.Select("", strOrderByString)
        ' -- Put Column Heading ---------------------------------------------
        strTemp = ""
        arrParm = Split(dtReport.Rows(intReportLoop).Item("ReportString"), "|")

        If Val(arrParm(61)) = 1 Then
            If intReportMode = 6 Then 'For CSV
                strTemp = "Sr.No" & vbTab
            Else
                strTemp = "<td align='center' valign='middle' class='questions Bold XXSmall BorderLeft, BorderTop BorderBottom BorderRightWhite" & " '>Sr.No</td>"
            End If
        End If

        For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            If intReportMode = 6 Then 'For CSV
                strTemp &= IIf(intColLoop > 0, vbTab, "") _
                    & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
            Else
                strTemp &= "<td align='center' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtNewReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'>" _
                & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"
            End If
        Next
        If intReportMode <> 6 Then
            strTemp = "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
              & "<tr class='silver' align=center valign=middle>" & strTemp & "</tr>"
        End If
        PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), strTemp)
        ' -------------------------------------------------------------------
        intDisplayRowLoop = 0
        While intRowLoop < dr.Length
            dRow = dr(intRowLoop)
            ReDim dblDTotal(dtUserColumnHdr.Rows.Count - 1), strLastColumnValue(dtUserColumnHdr.Rows.Count - 1)

            ' Supress Repeated Values
            strRowString = "" : strLastRowString = ""
            Do While intRowLoop < dr.Length
                ' Build Row String
                strRowString = ""
                For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                    If dtUserColumnHdr.Rows(intColLoop).Item("FieldFormula") < 1 Then
                        strRowString &= "|" & GetCellValueString(dr(intRowLoop), dtUserColumnHdr.Rows(intColLoop)) & "|"
                    End If
                Next
                If Trim(strLastRowString) <> "" And strRowString <> strLastRowString Then Exit Do
                For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                    If dtUserColumnHdr.Rows(intColLoop).Item("FieldFormula") = 1 Then
                        dblDTotal(intColLoop) += dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))
                    ElseIf dtUserColumnHdr.Rows(intColLoop).Item("FieldFormula") = 2 Then
                        If Trim(dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))) <> Trim(strLastColumnValue(intColLoop)) Then
                            dblDTotal(intColLoop) += 1
                        End If
                        strLastColumnValue(intColLoop) = Trim(dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName")))
                    End If
                Next
                intRowLoop += 1
                strLastRowString = strRowString
            Loop

            ' Print Row 
            strTemp = "" ': strAnchorString = GetAnchorString(dRow, intDisplayRowLoop)
            If Val(arrParm(61)) = 1 Then
                intSno = intSno + 1
                strValue = intSno
                If intReportMode = 6 Then 'For CSV
                    strTemp = Val(strValue) & vbTab
                Else
                    strTemp &= "<td valign=top align='right' class='questions BorderRight BorderBottom,BorderLeft')> " _
                            & strValue & "&nbsp;</td>"
                End If
            End If

            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                If UCase(Mid(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"), 1, 3)) <> "_H_" Then
                    If dtUserColumnHdr.Rows(intColLoop).Item("FieldFormula") > 0 Then
                        strValue = Format(dblDTotal(intColLoop), "##,##0.##")
                    Else
                        strValue = GetCellValueString(dRow, dtUserColumnHdr.Rows(intColLoop))
                    End If
                    If intReportMode = 6 Then       'For CSV
                        strTemp &= IIf(intColLoop > 0, vbTab, "") _
                             & Replace(Replace(Replace(strValue, Chr(10), ""), Chr(13), " "), vbTab, " ")
                    Else
                        strTemp &= "<td valign=top align='" & IIf(dtUserColumnHdr.Rows(intColLoop).Item("FieldType") = "N", "right", "left") & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                           & strValue & "&nbsp;</td>"
                    End If

                End If
            Next
            If intReportMode <> 6 Then strTemp = "<tr>" & strTemp & "<input type='hidden' name='hdRowLoop' id='hdRowLoop' /></tr>"
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), strTemp)
            intDisplayRowLoop += 1

        End While
        strTemp = ""
        ' -------------------------------------------------------------------
        If intReportMode <> 6 Then strTemp = "<tr>" & strTemp & "<tr></TABLE>"
        PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), strTemp)
    End Sub
    Private Sub FormatReportNoFieldPicker(ByVal intReportMode As Integer)
        Dim intColLoop, intRowLoop, intSno As Integer
        Dim strValue, strTemp, arrParm() As String

        ' -- Put Column Heading ---------------------------------------------
        strTemp = ""
        arrParm = Split(dtReport.Rows(intReportLoop).Item("ReportString"), "|")
        If Val(arrParm(61)) = 1 Then
            strTemp = "<td align='center' valign='middle' class='questions Bold XXSmall BorderLeft, BorderTop BorderBottom BorderRightWhite" & " '>Sr.No</td>"
        End If
        For intColLoop = 0 To dtNewReport.Columns.Count - 1
            If UCase(Mid(dtNewReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                strTemp &= "<td align='center' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtNewReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'>" _
                    & Replace(dtNewReport.Columns(intColLoop).ColumnName, "_", " ") & "</td>"
            End If
        Next
        strTemp = "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
                & "<tr class='silver' align=center valign=middle>" & strTemp & "</tr>"
        PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), strTemp)
        ' -------------------------------------------------------------------
        If Val(arrParm(61)) = 1 Then
            intSno = intSno + 1
            strValue = intSno
            strTemp &= "<td valign=top align='right' class='questions BorderRight BorderBottom,BorderLeft')> " _
                    & strValue & "&nbsp;</td>"
        End If
        ' -- Put Body -------------------------------------------------------
        While Not intRowLoop > dtNewReport.Rows.Count - 1
            strTemp = ""
            For intColLoop = 0 To dtNewReport.Columns.Count - 1
                If UCase(Mid(dtNewReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                    If IsDBNull(dtNewReport.Rows(intRowLoop).Item(intColLoop)) Then
                        strValue = ""
                    Else
                        If InStr(Common.dateDataTypes, "--" & LCase(dtNewReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                            strValue = Common.DateCheck.DateToString(dtNewReport.Rows(intRowLoop).Item(intColLoop), intDtFormat, True)
                        Else
                            strValue = dtNewReport.Rows(intRowLoop).Item(intColLoop)
                        End If
                    End If
                End If

                'strAnchorString = GetAnchorString(dtReport.Rows(intRowLoop), intRowLoop)
                strTemp &= "<td valign=top align='left' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                        & "" _
                        & strValue & "</a>&nbsp;</td>"
            Next

            strTemp = "<tr>" & strTemp & "<input type='hidden' name='hdRowLoop' id='hdRowLoop' /></tr>"
            PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), strTemp)

            intRowLoop += 1
        End While
        ' -------------------------------------------------------------------

        PutValue(Val(dtReport.Rows(intReportLoop).Item("AttachmentType")), "</TABLE>")
    End Sub
    Private Function GetCellValueString(ByVal dataRow As DataRow, ByVal configRow As DataRow) As String
        Dim intFieldPrecision As Integer
        Dim strNumberFormat, strFieldName, strFieldType As String

        GetCellValueString = ""

        strFieldName = configRow.Item("FieldName")
        strFieldType = configRow.Item("FieldType")
        intFieldPrecision = configRow.Item("FieldPrecision")
        Try

            If IsDBNull(dataRow.Item(strFieldName)) Then
                GetCellValueString = ""
            Else
                If strFieldType = "D" Then
                    GetCellValueString = Common.DateCheck.DateToString(dataRow.Item(strFieldName), intDtFormat, True)
                ElseIf strFieldType = "W" Then
                    GetCellValueString = Format(dataRow.Item(strFieldName), "ddd")
                ElseIf strFieldType = "N" Then
                    strNumberFormat = "##,##0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")
                    GetCellValueString = Format(dataRow.Item(strFieldName), strNumberFormat)
                ElseIf strFieldType = "I" Then
                    If Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 8 And Trim(dataRow.Item(strFieldName)) <> "" Then        ' Export to Excel
                        GetCellValueString = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Replace(Trim(dataRow.Item(strFieldName)), "/", "!~|")
                        'Trim(dataRow.Item(strFieldName))
                    ElseIf Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 6 Then                                               ' Export to CSV
                        GetCellValueString = Trim(dataRow.Item("_h_" & strFieldName & "_Name"))
                    ElseIf InStr("__0__7__9__", "_" & Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) & "_") > 0 And Trim(dataRow.Item(strFieldName)) <> "" Then '  HTML, Word, Form
                        strNumberFormat = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                            "/ImageThumb/frmThumbNail.aspx?ImageName=" & Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Replace(Trim(dataRow.Item(strFieldName)), "/", "!~|") & _
                            "&Width=" & Val(dataRow.Item("_h_" & strFieldName & "_Width")) & _
                            "&Height=" & Val(dataRow.Item("_h_" & strFieldName & "_Height"))
                        GetCellValueString = "<img src='" & strNumberFormat & "' alt='" & Replace(Trim(dataRow.Item("_h_" & strFieldName & "_Name")), "'", "&#39;") & "' border='0' />"
                    Else
                        GetCellValueString = "&nbsp;"
                    End If

                    'If Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 0 Or Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 9 Or Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 7 Then 'html,word,Form
                    '    Select Case strFieldName
                    '        Case "FileIcon_"
                    '            If Trim(dataRow.Item("FileIcon_")) <> "" Then
                    '                strNumberFormat = common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                    '                  & "SRImage\" & Trim(dataRow.Item("_h_ImageName"))
                    '                strNumberFormat = common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                    '                        "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strNumberFormat, "/", Chr(7)) & _
                    '                        "&Width=120&Height=120"
                    '            Else
                    '                strNumberFormat = common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/SysImages/clip.gif"
                    '            End If
                    '            GetCellValueString = "<img src='" & strNumberFormat & "' alt='" & dataRow.Item("_h_ReportExtn") & " File' style='border: none' />"
                    '    End Select
                    'ElseIf Val(dtReport.Rows(intReportLoop).Item("AttachmentType")) = 6 Then 'To Import In  CSV
                    '    Select Case strFieldName
                    '        Case "FileIcon_"
                    '            strNumberFormat = Trim(dataRow.Item("_h_ImageTitle"))
                    '            GetCellValueString = strNumberFormat
                    '    End Select
                    'Else
                    '    Select Case strFieldName
                    '        Case "FileIcon_"
                    '            If Trim(dataRow.Item("FileIcon_")) <> "" Then   'To Import In Excel
                    '                strNumberFormat = common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                    '                  & "SRImage\" & Trim(dataRow.Item("_h_ImageName"))
                    '            Else
                    '                strNumberFormat = common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "SysImages\clip.gif"
                    '            End If
                    '            GetCellValueString = strNumberFormat
                    '    End Select

                    'End If

                ElseIf strFieldType = "Z" And intFieldPrecision > 0 Then
                    GetCellValueString = FrontObject.removeZeros(dataRow.Item(strFieldName), intFieldPrecision)
                Else
                    GetCellValueString = dataRow.Item(strFieldName)
                End If
            End If
        Catch ex As Exception
            GetCellValueString = "Error: " & ex.Message
        End Try
    End Function
    Private Sub PutValue(ByVal intReportMode As Integer, ByVal strString As String)
        If intReportMode = 0 Then
            HttpContext.Current.Response.Write(strString)
        Else
            fw.WriteLine(strString)
        End If
    End Sub
#End Region

#End Region

#Region " Send An Email "
    Public Function FetchRecipient() As String
        FetchRecipient = ""
        Try
            If intMailLoop < dtMail.Rows.Count Then
                FetchRecipient = Trim(dtMail.Rows(intMailLoop).Item("UserName")) _
                    & "|" & Trim(dtMail.Rows(intMailLoop).Item("UserEmail"))
            End If
        Catch ex As Exception
            ErrorMessage = ex.Message
            FetchRecipient = ""
        End Try
    End Function
    Public Function SendMail() As Boolean
        Try
            If intMailLoop < dtMail.Rows.Count Then
                SendMail = SendAnEmail(dtMail.Rows(intMailLoop).Item("UserEmail"))
                If SendMail Then intSuccessMailCount += 1
            End If
        Catch ex As Exception
            ErrorMessage = ex.Message
            SendMail = False
        End Try
        intMailLoop += 1
    End Function
    Private Function SendAnEmail(ByVal Recipient As String) As Boolean

        If IsNothing(Message) Then Return False
        If IsNothing(smtpClient) Then Return False

        ' --- Set Recipient -------------------------------------
        If Trim(Recipient) = "" Then Return False
        Message.To.Clear()
        Message.To.Add(Recipient)
        ' -------------------------------------------------------

        ' --- Send Message --------------------------------------
        Try
            smtpClient.Timeout = 200000
            smtpClient.Send(Message)

        Catch ex As Exception
            ErrorMessage = ex.Message
            Return False
        End Try
        ' -------------------------------------------------------

        Return True
    End Function
#End Region

    Private Function MakeDT() As DataTable
        Dim strSQL As String
        Dim ds0 As DataSet
        strSQL = "Select Convert(varchar(20),'') As ColumnNo, Convert(varchar(100),'') As FormulaFieldValue Where 1=2 "
        ds0 = Common.GetData(strSQL)
        Return ds0.Tables(0)
    End Function
    Public Function SendMail(ByVal strReceiptEmail As String, ByVal Subject As String, ByVal strAttachmentFile As String, Optional ByVal strBody As String = "") As Boolean
        Dim strEmail As String
        Dim blnSuccess, blnFileExist As Boolean
        blnSuccess = False
        ' ==== Build Mail Message =============================================
        Message = New System.Net.Mail.MailMessage

        ' --- Get Sender's Email Address ------------------------
        If Trim(strSMTPUser) = "" Then
            strEmail = "BuyerEase" & "@" & strEmailSuffix
        Else
            strEmail = Trim(strSMTPUser) & IIf(InStr(strSMTPUser, "@") > 0, "", "@" & strEmailSuffix)
        End If

        Message.From = New System.Net.Mail.MailAddress(strEmail)
        ' -------------------------------------------------------
        blnFileExist = System.IO.File.Exists(strAttachmentFile)
        ' --- Write Mail ----------------------------------------
        Message.Subject = Subject
        Message.IsBodyHtml = True
        If strBody <> "" Then
            Message.Body = strBody
        Else
            If blnFileExist Then
                Message.Body = "Please find enclosed the report"
            Else
                Message.Body = "File Not found, Please check your request details... "
            End If
        End If
        ' -------------------------------------------------------
        Try
            ' --- Add Attachments -----------------------------------
            If blnFileExist Then
                Dim MailAttachments As System.Net.Mail.Attachment
                MailAttachments = New System.Net.Mail.Attachment(strAttachmentFile)
                Message.Attachments.Add(MailAttachments)
                MailAttachments = Nothing
            End If
            blnSuccess = SendAnEmail(strReceiptEmail)
        Catch
            blnSuccess = False
        End Try
        Return blnSuccess
    End Function

#Region "TNA Activity Alert"
    Private dtTNAAlert As DataTable
    Public intTNALoop, intSuccessTNACount As Integer
    Public ReadOnly Property TNALoop() As Integer
        Get
            TNALoop = intTNALoop
        End Get
    End Property
    Public ReadOnly Property SuccessTNACount() As Integer
        Get
            SuccessTNACount = intSuccessTNACount
        End Get
    End Property
    Public ReadOnly Property TotalTNA() As Integer
        Get
            If IsNothing(dtTNAAlert) Then
                TotalTNA = 0
            Else
                TotalTNA = dtTNAAlert.Rows.Count
            End If
        End Get
    End Property
    Public Sub LoadTNAAlertSet(Optional ByVal iType As Integer = 0)
        strQry = "Select  TNA.Task_ID,TNA.TaskType,TNA.Task_RowID,TNA.AssignDate,TNA.TargetDate,TNA.TComplete,TNA.Task_Status,TNA.Task_Date,  " & _
               " ISNULL(gd.MainDescr,'['+ISNULL(sys.MainDescr,'')+']') As T_ActivityDS,TNA.Other2 As ActivityID,ISNULL(gd.numVal3,0) As ActivityType, " & _
               " (Isnull(SubTeamHeader.UserName,'')+'('+SubTeamHeader.TeamTypeAbbrv+')') As ResponsibleUser,TNA.UserID,SubTeamHeader.Email, " & _
               " Convert(int,PoHdr.Status) As POStatus,ItemHdr.Status As POItemStatus, PoHdr.POType,(Case When (SELECT dbo.[SetDateTime](TNA.AssignDate))=(SELECT dbo.[SetDateTime](GETDATE())) Then 1 Else 0 End) As MsgType, " & _
               " Isnull(POHdr.IIPoNo,'') As IIPoNo,POHdr.ReciptDate,POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo,POHdr.BuyerPODt, " & _
               " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') as CompanyDS,ISNULL(Cust.DisplayName,'') as CustomerDS,ISNULL(POHdr.VendorID,'') As VendorID, ISNULL(Ven.DisplayName,'') as VendorDS, " & _
               " ISNULL(ItemHdr.ItemID, '') as ItemID, ItemHdr.ItemSet, ISNULL(ItemHdr.ItemSetIDs, '') as ItemSetIDs, " & _
               " ISNULL(Itm.ItemNo, '') as ItemNo, ISNULL(Itm.ItemDescr, '') as ItemDescr, " & _
               " POTNA.JointResponsibilityID,ISNULL(Cust.EMail,'') as CustEmail,ISNULL(Ven.EMail,'') as VenEmail,0 As iType " & _
               " from [Calendar_Data] TNA " & _
               " Inner Join POTNA on  POTNA.pRowID=TNA.Task_RowID " & _
               " Inner Join POITemDtl ItemDtl on ItemDtl.pRowID= TNA.Other3 " & _
               " Inner Join POITEMHdr ItemHdr on ItemHdr.pRowID= ItemDtl.POITEMHdrID " & _
               " Inner Join POHdr PoHdr on PoHdr.pRowID= ItemHdr.POID " & _
               " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = TNA.Other2 " & _
               " Left Join sysData22 sys on sys.GenID = '03' And sys.MainID = Isnull(TNA.Other4 ,0) " & _
               " Left Join SubTeamHeader  on SubTeamHeader.pRowID=TNA.UserID " & _
               " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
               " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
               " Left Join ItemMst Itm On Itm.pRowID = ItemDtl.ItemID " & _
               " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
               " Where TNA.Task_ID=0 And TNA.TComplete Is Null  " & _
               " And TNA.AssignDate>= (SELECT dbo.[SetDateTime](GETDATE())) "
        If iType > 1 Then

            strQry &= " Union "

            strQry &= "Select  TNA.Task_ID,TNA.TaskType,TNA.Task_RowID,TNA.AssignDate,TNA.TargetDate,TNA.TComplete,TNA.Task_Status,TNA.Task_Date,  " & _
                 " ISNULL(gd.MainDescr,'['+ISNULL(sys.MainDescr,'')+']') As T_ActivityDS,TNA.Other2 As ActivityID,ISNULL(gd.numVal3,0) As ActivityType, " & _
                 " ISNULL(Cust.DisplayName,'') As ResponsibleUser,POHdr.CustomerID As UserID,ISNULL(Cust.EMail,'') As Email, " & _
                 " Convert(int,PoHdr.Status) As POStatus,ItemHdr.Status As POItemStatus, PoHdr.POType,(Case When (SELECT dbo.[SetDateTime](TNA.AssignDate))=(SELECT dbo.[SetDateTime](GETDATE())) Then 1 Else 0 End) As MsgType, " & _
                 " Isnull(POHdr.IIPoNo,'') As IIPoNo,POHdr.ReciptDate,POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo,POHdr.BuyerPODt, " & _
                 " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') as CompanyDS,ISNULL(Cust.DisplayName,'') as CustomerDS,ISNULL(POHdr.VendorID,'') As VendorID, ISNULL(Ven.DisplayName,'') as VendorDS, " & _
                 " ISNULL(ItemHdr.ItemID, '') as ItemID, ItemHdr.ItemSet, ISNULL(ItemHdr.ItemSetIDs, '') as ItemSetIDs, " & _
                 " ISNULL(Itm.ItemNo, '') as ItemNo, ISNULL(Itm.ItemDescr, '') as ItemDescr, " & _
                 " POTNA.JointResponsibilityID,ISNULL(Cust.EMail,'') as CustEmail,ISNULL(Ven.EMail,'') as VenEmail,1 As iType " & _
                 " from [Calendar_Data] TNA " & _
                 " Inner Join POTNA on  POTNA.pRowID=TNA.Task_RowID " & _
                 " Inner Join POITemDtl ItemDtl on ItemDtl.pRowID= TNA.Other3 " & _
                 " Inner Join POITEMHdr ItemHdr on ItemHdr.pRowID= ItemDtl.POITEMHdrID " & _
                 " Inner Join POHdr PoHdr on PoHdr.pRowID= ItemHdr.POID " & _
                 " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = TNA.Other2 " & _
                 " Left Join sysData22 sys on sys.GenID = '03' And sys.MainID = Isnull(TNA.Other4 ,0) " & _
                 " Left Join SubTeamHeader  on SubTeamHeader.pRowID=TNA.UserID " & _
                 " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                 " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                 " Left Join ItemMst Itm On Itm.pRowID = ItemDtl.ItemID " & _
                 " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                 " Where TNA.Task_ID=0 And TNA.TComplete Is Null And  POTNA.JointResponsibilityID In ('01','1') " & _
                 " And TNA.AssignDate>= (SELECT dbo.[SetDateTime](GETDATE())) "


            strQry &= " Union "

            strQry &= "Select  TNA.Task_ID,TNA.TaskType,TNA.Task_RowID,TNA.AssignDate,TNA.TargetDate,TNA.TComplete,TNA.Task_Status,TNA.Task_Date,  " & _
                 " ISNULL(gd.MainDescr,'['+ISNULL(sys.MainDescr,'')+']') As T_ActivityDS,TNA.Other2 As ActivityID,ISNULL(gd.numVal3,0) As ActivityType, " & _
                 " ISNULL(Ven.DisplayName,'') As ResponsibleUser,ISNULL(POHdr.VendorID,'') As UserID,ISNULL(Ven.EMail,'') As Email, " & _
                 " Convert(int,PoHdr.Status) As POStatus,ItemHdr.Status As POItemStatus, PoHdr.POType,(Case When (SELECT dbo.[SetDateTime](TNA.AssignDate))=(SELECT dbo.[SetDateTime](GETDATE())) Then 1 Else 0 End) As MsgType, " & _
                 " Isnull(POHdr.IIPoNo,'') As IIPoNo,POHdr.ReciptDate,POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo,POHdr.BuyerPODt, " & _
                 " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') as CompanyDS,ISNULL(Cust.DisplayName,'') as CustomerDS,ISNULL(POHdr.VendorID,'') As VendorID, ISNULL(Ven.DisplayName,'') as VendorDS, " & _
                 " ISNULL(ItemHdr.ItemID, '') as ItemID, ItemHdr.ItemSet, ISNULL(ItemHdr.ItemSetIDs, '') as ItemSetIDs, " & _
                 " ISNULL(Itm.ItemNo, '') as ItemNo, ISNULL(Itm.ItemDescr, '') as ItemDescr, " & _
                 " POTNA.JointResponsibilityID,ISNULL(Cust.EMail,'') as CustEmail,ISNULL(Ven.EMail,'') as VenEmail,1 As iType " & _
                 " from [Calendar_Data] TNA " & _
                 " Inner Join POTNA on  POTNA.pRowID=TNA.Task_RowID " & _
                 " Inner Join POITemDtl ItemDtl on ItemDtl.pRowID= TNA.Other3 " & _
                 " Inner Join POITEMHdr ItemHdr on ItemHdr.pRowID= ItemDtl.POITEMHdrID " & _
                 " Inner Join POHdr PoHdr on PoHdr.pRowID= ItemHdr.POID " & _
                 " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = TNA.Other2 " & _
                 " Left Join sysData22 sys on sys.GenID = '03' And sys.MainID = Isnull(TNA.Other4 ,0) " & _
                 " Left Join SubTeamHeader  on SubTeamHeader.pRowID=TNA.UserID " & _
                 " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                 " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                 " Left Join ItemMst Itm On Itm.pRowID = ItemDtl.ItemID " & _
                 " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                 " Where TNA.Task_ID=0 And TNA.TComplete Is Null And  POTNA.JointResponsibilityID In ('02','2') " & _
                 " And TNA.AssignDate>= (SELECT dbo.[SetDateTime](GETDATE())) "
        End If

        ds = Common.GetData(strQry)
        dtTNAAlert = ds.Tables(0)
    End Sub
    Public Function FetchTNAAlert() As String
        FetchTNAAlert = ""
        Try
            If intReportLoop < dtTNAAlert.Rows.Count Then
                FetchTNAAlert = Trim(dtTNAAlert.Rows(intTNALoop).Item("TaskType"))
            End If
        Catch ex As Exception
            ErrorMessage = ex.Message
            FetchTNAAlert = ""

        End Try
    End Function
    Public Sub MoveToNextTNA()
        intTNALoop += 1
    End Sub
    Public Function GenerateTNAAlert() As Boolean
        Try
            If intTNALoop < dtTNAAlert.Rows.Count Then
                GenerateTNAAlert = GenerateATNAAlert(dtTNAAlert.Rows(intTNALoop).Item("Task_RowID"))
                If GenerateTNAAlert Then intSuccessTNACount += 1
            End If
        Catch ex As Exception
            ErrorMessage = ex.Message
            Return False
        End Try
        Return True
    End Function
    Private Function GenerateATNAAlert(ByVal strURepID As String) As Boolean
        Dim strEmail, strMsg As String
        ' -------------------------------------------------------
        HasData = True
        If Trim(dtTNAAlert.Rows(intTNALoop).Item("Email")) = "" Then HasData = False
        intMailLoop = 0 : intSuccessMailCount = 0
        ' -------------------------------------------------------
        CommonFxn = HttpContext.Current.Session("CommonFxn")
        ' ==== Build Mail Message =============================================
        Message = New System.Net.Mail.MailMessage

        ' --- Get Sender's Email Address ------------------------
        If Trim(strSMTPUser) = "" Then
            strEmail = "BuyerEase" & "@" & strEmailSuffix
        Else
            strEmail = Trim(strSMTPUser) & IIf(InStr(strSMTPUser, "@") > 0, "", "@" & strEmailSuffix)
        End If

        Message.From = New System.Net.Mail.MailAddress(strEmail)
        ' -------------------------------------------------------
        strMsg = "Dear " & Trim(dtTNAAlert.Rows(intTNALoop).Item("ResponsibleUser")) & ","
        strMsg &= "<br/><br/>"

        If (Val(dtTNAAlert.Rows(intReportLoop).Item("MsgType")) > 0) Then
            strMsg &= "PO TnA Activity [" & Trim(dtTNAAlert.Rows(intTNALoop).Item("T_ActivityDS")) & "] has been assigned on " & CommonFxn.DateCheck.DateToString(dtTNAAlert.Rows(intTNALoop).Item("AssignDate")) & ".The details are as follows:"
        Else
            strMsg &= "PO TnA activity [" & Trim(dtTNAAlert.Rows(intTNALoop).Item("T_ActivityDS")) & "] has been pending. The details are as follows:"
        End If



        strMsg &= "<br><br>"

        strMsg &= "<table width='100%' cellspacing='0' cellpadding='0' border='0'>"

        strMsg &= "<tr height='24px'>"
        strMsg &= "<td colspan='6' style='FONT-VARIANT: small-caps;font-weight:bold;background-color: silver;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;border-right:silver thin solid;' nowrap='nowrap' valign='middle' >"
        strMsg &= "PO and Item Detail&nbsp;"
        strMsg &= "</td>"
        strMsg &= "</tr>"
        'First Row Start
        strMsg &= "<tr height='24px'>"
        strMsg &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Company&nbsp;</td> "
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= Trim(dtTNAAlert.Rows(intTNALoop).Item("CompanyDS"))
        strMsg &= "</td>"
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>PO Temp No&nbsp;</td>"
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= Trim(dtTNAAlert.Rows(intTNALoop).Item("IIPoNo"))
        strMsg &= "</td>"
        strMsg &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>ReciptDate&nbsp;</td> "
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;'>"
        strMsg &= CommonFxn.DateCheck.DateToString(dtTNAAlert.Rows(intTNALoop).Item("ReciptDate"))
        strMsg &= "</td>"
        strMsg &= "</tr>"
        'First Row End

        'Second Row Start
        strMsg &= "<tr height='24px'>"
        strMsg &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Customer&nbsp;</td> "
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= Trim(dtTNAAlert.Rows(intTNALoop).Item("CustomerDS"))
        strMsg &= "</td>"
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Buyer PO No&nbsp;</td>"
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= Trim(dtTNAAlert.Rows(intTNALoop).Item("BuyerPONo"))
        strMsg &= "</td>"
        strMsg &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Buyer PO Date&nbsp;</td> "
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;'>"
        strMsg &= CommonFxn.DateCheck.DateToString(dtTNAAlert.Rows(intTNALoop).Item("BuyerPODt"))
        strMsg &= "</td>"
        strMsg &= "</tr>"
        'Second Row End

        'Third Row Start
        strMsg &= "<tr height='24px'>"
        strMsg &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Vendor&nbsp;</td> "
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= Trim(dtTNAAlert.Rows(intTNALoop).Item("VendorDS"))
        strMsg &= "</td>"
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Item Set&nbsp;</td>"
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= Trim(dtTNAAlert.Rows(intTNALoop).Item("ItemSet"))
        strMsg &= "</td>"
        strMsg &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Item Descr&nbsp;</td> "
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;'>"
        strMsg &= Trim(dtTNAAlert.Rows(intTNALoop).Item("ItemDescr"))
        strMsg &= "</td>"
        strMsg &= "</tr>"
        'Third Row End


        strMsg &= "<tr height='24px'>"
        strMsg &= "<td colspan='6' style='FONT-VARIANT: small-caps;font-weight:bold;background-color: silver;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;border-right:silver thin solid;' nowrap='nowrap' valign='middle' >"
        strMsg &= "Activity Detail&nbsp;"
        strMsg &= "</td>"
        strMsg &= "</tr>"

        'TNA Start
        strMsg &= "<tr height='24px'>"
        strMsg &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Activity&nbsp;</td> "
        strMsg &= "<td colspan='2' style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= Trim(dtTNAAlert.Rows(intTNALoop).Item("T_ActivityDS"))
        strMsg &= "</td>"
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Responsible User&nbsp;</td>"
        strMsg &= "<td colspan='2' style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= Trim(dtTNAAlert.Rows(intTNALoop).Item("ResponsibleUser"))
        strMsg &= "</td>"

        strMsg &= "</tr>"
        strMsg &= "<tr height='24px'>"
        strMsg &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Intial Date&nbsp;</td> "
        strMsg &= "<td colspan='2' style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= CommonFxn.DateCheck.DateToString(dtTNAAlert.Rows(intTNALoop).Item("AssignDate"))
        strMsg &= "</td>"
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Target Date&nbsp;</td>"
        strMsg &= "<td colspan='2' style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= CommonFxn.DateCheck.DateToString(dtTNAAlert.Rows(intTNALoop).Item("TargetDate"))
        strMsg &= "</td>"
        strMsg &= "</tr>"

        strMsg &= "</tr>"
        strMsg &= "<tr height='24px'>"
        strMsg &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Joint Responsible&nbsp;</td> "
        strMsg &= "<td colspan='2' style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= IIf(Val(dtTNAAlert.Rows(intTNALoop).Item("JointResponsibilityID")) = 1, "Customer", IIf(Val(dtTNAAlert.Rows(intTNALoop).Item("JointResponsibilityID")) = 2, "Vendor", IIf(Val(dtTNAAlert.Rows(intTNALoop).Item("JointResponsibilityID")) = 21, "Agencies", "")))
        strMsg &= "</td>"
        strMsg &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>&nbsp;</td>"
        strMsg &= "<td colspan='2' style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
        strMsg &= "</td>"
        strMsg &= "</tr>"

        'TNA End
        strMsg &= "<tr>"
        strMsg &= "<td style='border-top:silver thin solid;border-right:silver thin solid;' colspan='6'></td>"
        strMsg &= "</tr>"

        strMsg &= "</table>"

        strMsg &= "<br><br>For more detail Login your account....."
        strMsg &= "<br><br>"

        strMsg &= "<P align='left'>" & _
               "<Font face='Arial' size='2'>Thanks & Regards.</Font><br>" & _
               "<Font face='Arial' size='2'><strong> " & Replace(Trim(CommonFxn.User.Name), "'", "&#39;") & "</strong></Font>" & _
               "</P>"

        ' --- Write Mail ----------------------------------------
        Message.Subject = "BuyerEase:PO TNA Activity Alert!"
        Message.IsBodyHtml = True
        Message.Body = strMsg
        ' -------------------------------------------------------

        ' --- Add Attachments -----------------------------------
        'Dim MailAttachments As System.Net.Mail.Attachment
        'MailAttachments = New System.Net.Mail.Attachment(strRepName)
        'Message.Attachments.Add(MailAttachments)
        'MailAttachments = Nothing
        'RepPDfView.rptObject.Close()
        'RepPDfView.rptObject.Dispose()
        ' -------------------------------------------------------
        ' ======================================================================

        'Email Log File-10June2015(DK)
        If Val(dtTNAAlert.Rows(intTNALoop).Item("iType")) > 0 Then
            FrontObject.EmailSendingLog(1, "TNAALERT", "PO TNA Activity Alert!", Trim(dtTNAAlert.Rows(intTNALoop).Item("Email")), "BuyerEase:PO TNA Activity Alert!", Trim(dtTNAAlert.Rows(intTNALoop).Item("UserID")), "", "", "", Trim(dtTNAAlert.Rows(intTNALoop).Item("Task_RowID")), "", 1, "", "")
        Else
            FrontObject.EmailSendingLog(1, "TNAALERT", "PO TNA Activity Alert!", Trim(dtTNAAlert.Rows(intTNALoop).Item("Email")), "BuyerEase:PO TNA Activity Alert!", "", "", "", Trim(dtTNAAlert.Rows(intTNALoop).Item("UserID")), Trim(dtTNAAlert.Rows(intTNALoop).Item("Task_RowID")), "", 1, "", "")
        End If


        Return True
    End Function
    Public Function GenerateTNAAlert_And_Send() As Boolean
        Try
            If intTNALoop < dtTNAAlert.Rows.Count Then
                GenerateTNAAlert_And_Send = GenerateATNAAlert(dtTNAAlert.Rows(intTNALoop).Item("Task_RowID"))
                If GenerateTNAAlert_And_Send And SendAnEmail(dtTNAAlert.Rows(intTNALoop).Item("Email")) Then intSuccessTNACount += 1
            End If
        Catch ex As Exception
            ErrorMessage = ex.Message
            Return False
        End Try
        Return True
    End Function
#End Region


End Class

