Imports System.IO
Namespace BuyerEaseBH

    Partial Class ProcessMailNoJavascript
        Inherits System.Web.UI.Page
#Region " Class level variables "
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public RepMail As RepFxnMail
        Public strOptionID, strResult As String
        Public bRobot As Boolean
        Public iNotSuccess As Integer
        Public intRptTrue, IntTNATrue As Integer
        Private file As StreamWriter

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

#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(ProcessMailNoJavascript))
            intRptTrue = 0 : IntTNATrue = 0
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strOptionID = Trim(Request("OptionID"))

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            bRobot = Not CommonFxn.User.LoggedIn And UCase(Trim(Request("OpenFrom"))) = "WIN"
            If bRobot Then
                If Not ValidateRobot() Then
                    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                    Exit Sub
                End If
            ElseIf Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
                Exit Sub
            End If

            Dim filePath = Path.Combine(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput), "EmailLog")

            Directory.CreateDirectory(filePath) ' Create Directory if not exists, if exists do nothing


            'file = New System.IO.StreamWriter(Path.Combine(filePath, "Log" + DateTime.Now.ToString("dd_MM_yyyy_hh_mm_ss") + ".txt"))


            ' ----- Write content of the file again in file to prevent overridden -----
            Dim fileContent As String = String.Empty
            If (System.IO.File.Exists(Path.Combine(filePath, "Log_" + DateTime.Now.ToString("dd_MMM_yyyy") + ".txt"))) Then
                fileContent = System.IO.File.ReadAllText(Path.Combine(filePath, "Log_" + DateTime.Now.ToString("dd_MMM_yyyy") + ".txt"))
            End If
            file = New System.IO.StreamWriter(Path.Combine(filePath, "Log_" + DateTime.Now.ToString("dd_MMM_yyyy") + ".txt"))
            file.WriteLine(fileContent)
            ' -------------------------------------------------------------------------
            file.WriteLine("")
            file.WriteLine(" *************** " & DateTime.Now.ToString("dd_MMM_yyyy HH:mm") & " ***********************")

            Try

                PrepareReport()

                strResult = PrepareToSend()

                Dim arr = Split(strResult, "|")
                If arr(0) = "0" Then
                    ' ------------- Run --------------------------------
                    Dim iProcessError = 0, iMailError = 0
                    While (1)
                        iProcessError = ShowNextReport()
                        If (iProcessError <> 0) Then Exit While
                        iProcessError = CInt(GenerateNextReport())
                        'if (iProcessError != 0) continue;

                        While (iProcessError = 0)
                            iMailError = FetchNextMail()
                            If (iMailError <> 0) Then Exit While
                            iMailError = CInt(SendNextMail())
                            If (iMailError <> 0) Then Continue While
                        End While
                        If (iProcessError = 0 OrElse iProcessError = 7) Then UpdateReportDone()
                    End While
                    ' --------------------------------------------------

                    ' ------------- Stop -------------------------------
                    ProcessComplete()
                    ' --------------------------------------------------
                Else
                    ' Error
                End If
            Catch ex As Exception
                WriteMailLog("Exception :- " & ex.Message)
            Finally
                file.Dispose()
            End Try

            Me.Title = "Generate Reports"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        'Protected Sub Page_Unload(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Unload
        '    Session("RepMail") = Nothing
        'End Sub
#End Region

        Private Function ValidateRobot() As Boolean
            Dim openFrom, regKey, version, sLoginID, sPwd As String
            openFrom = Trim(Request("OpenFrom"))
            sLoginID = Trim(Request("LoginID")) : sLoginID = Trim(CommonFxn.DecrypStr(sLoginID.Replace(" ", "+")))
            regKey = Trim(Request("regKey")) : regKey = Trim(CommonFxn.DecrypStr(regKey.Replace(" ", "+")))
            version = Trim(Request("Ver")) : version = Trim(CommonFxn.DecrypStr(version.Replace(" ", "+")))


            '------------- For Windows App --------------------------
            If Not (Trim(CommonFxn.SystemValues.Item("RegistrationKey")) = regKey And Trim(CommonFxn.SystemValues.Item("Version")) = version) Then Return False
            '--------------------------------------------------------

            '------------- Fetch Pawd -------------------------------

            sLoginID = CommonFxn.EncrypStr("", LCase(sLoginID), 50)
            sPwd = FrontObject.RetrieveInfo("UserMaster", "LoginName = '" & sLoginID & "'", "Password", True)
            If String.IsNullOrEmpty(sPwd) Then Return False

            '--------------------------------------------------------

            '------------- LogMe IN ---------------------------------
            If Not CommonFxn.User.OnLogon(sLoginID, sPwd, Request.UserHostAddress) Then Return False
            '--------------------------------------------------------
            Return True
        End Function

        Private Sub PrepareReport()
            ' -- Prepare Report due to send -----------------------------
            RepMail = New RepFxnMail(CommonFxn, strOptionID)
            RepMail.LoadReportSet()

            'For TNA Alert Activity For GMax By Deepak(02Jul2015)
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~58")) > 0 Then
                RepMail.LoadTNAAlertSet(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~58")))
                IntTNATrue = RepMail.TotalTNA
            End If

            Session("RepMail") = RepMail
            intRptTrue = RepMail.TotalReports


            ' -----------------------------------------------------------
        End Sub

#Region " Send Mails "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function PrepareToSend() As String
            Dim blnSuccess As Boolean

            ' -- Make Send Mail Object ----------------------------------
            RepMail = HttpContext.Current.Session("RepMail")
            ' -----------------------------------------------------------

            ' -- Initialize Mail Object ---------------------------------
            blnSuccess = False
            Try
                blnSuccess = RepMail.PrepareToSend()
            Catch ex As Exception
                PrepareToSend = "1|" & "Could Not initialize Mail Object!"
                Exit Function
            End Try
            HttpContext.Current.Session("RepMail") = RepMail
            ' -----------------------------------------------------------

            ' -- Build Message ------------------------------------------
            If blnSuccess Then
                PrepareToSend = "0|" & Format(RepMail.TotalReports, "##,##0")
            Else
                PrepareToSend = "1|" & Trim(RepMail.ErrorMessage)
            End If
            ' -----------------------------------------------------------
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function FetchNextReport() As String
            Dim strReportString As String

            RepMail = HttpContext.Current.Session("RepMail")

            If RepMail.ReportLoop < RepMail.TotalReports Then
                strReportString = RepMail.FetchReport
                If Trim(strReportString) <> "" Then
                    FetchNextReport = "0|" & Format(RepMail.ReportLoop + 1, "##,##0") _
                        & "|" & Format(RepMail.TotalReports, "##,##0") _
                        & "|" & strReportString
                Else
                    FetchNextReport = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                FetchNextReport = "9|" & Format(RepMail.SuccessReportCount, "##,##0") _
                    & "|" & Format(RepMail.TotalReports, "##,##0")
            End If
            HttpContext.Current.Session("RepMail") = RepMail
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function GenerateNextReport() As String
            Dim blnSuccess As Boolean

            RepMail = HttpContext.Current.Session("RepMail")
            If RepMail.ReportLoop < RepMail.TotalReports Then
                blnSuccess = RepMail.GenerateReport()
                If blnSuccess And Not RepMail.HasData Then
                    GenerateNextReport = "7|" & "report has NO Data"

                ElseIf blnSuccess Then
                    GenerateNextReport = "0|" & "report generated"
                Else
                    RepMail.MoveToNextReport()
                    GenerateNextReport = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                GenerateNextReport = "9|"
            End If

            Dim retVal = GenerateNextReport
            Dim arrRet = Split(retVal, "|")

            If Val(arrRet(0)) = 0 Then
                WriteMailLog("report generated" & vbNewLine)
            Else
                WriteMailLog("Error:- " & arrRet(1) & "")
            End If
            GenerateNextReport = arrRet(0)

            HttpContext.Current.Session("RepMail") = RepMail
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function FetchNextRecipient() As String
            Dim strRecipient As String

            RepMail = HttpContext.Current.Session("RepMail")

            If RepMail.MailLoop < RepMail.TotalMails Then
                strRecipient = RepMail.FetchRecipient
                If Trim(strRecipient) <> "" Then
                    FetchNextRecipient = "0|" & Format(RepMail.MailLoop + 1, "##,##0") _
                        & "|" & Format(RepMail.TotalMails, "##,##0") _
                        & "|" & strRecipient
                Else
                    FetchNextRecipient = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                FetchNextRecipient = "9|" & Format(RepMail.SuccessMailCount, "##,##0") _
                    & "|" & Format(RepMail.TotalMails, "##,##0")
            End If
            HttpContext.Current.Session("RepMail") = RepMail
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function SendNextMail() As String
            Dim blnSuccess As Boolean

            RepMail = HttpContext.Current.Session("RepMail")
            If RepMail.MailLoop < RepMail.TotalMails Then
                blnSuccess = RepMail.SendMail()
                If blnSuccess Then
                    SendNextMail = "0|" & "mail sent"
                Else
                    SendNextMail = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                SendNextMail = "9|"
            End If

            Dim arrRet = Split(SendNextMail, "|")

            If CInt(arrRet(0)) = 0 Then
                WriteMailLog(" mail sent.")
            Else
                WriteMailLog(" " & arrRet(1))
            End If

            SendNextMail = arrRet(0)

            HttpContext.Current.Session("RepMail") = RepMail
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Sub UpdateReportDone()
            RepMail = HttpContext.Current.Session("RepMail")
            RepMail.SetReportNextDue()
            HttpContext.Current.Session("RepMail") = RepMail
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function ProcessComplete() As String
            Return "9|"
        End Function

        Function ShowNextReport() As String
            Dim jString = ""
            Dim retVal = FetchNextReport()
            Dim arrRet = Split(retVal, "|")

            Select Case arrRet(0)
                Case "0" ' Show Report Details
                    jString = arrRet(1) & ". Generating report " & arrRet(3) & ""
                    WriteMailLog(jString)

                Case "9" ' Job Over
                    WriteMailLog("" & arrRet(1) & " out of " & arrRet(2) & " reports are successfully generated & sent.")
                    '    break;
                Case Else
                    ' Error
                    WriteMailLog("Error :- " & arrRet(1) & vbNewLine)
                    WriteMailLog("Error :- Process Aborted")
            End Select
            Return Val(arrRet(0))
        End Function

        Function FetchNextMail() As Integer
            Dim jString = ""
            Dim retVal = FetchNextRecipient()
            Dim arrRet = Split(retVal, "|")

            Select Case arrRet(0)
                Case "0" ' Show Report Details
                    jString = arrRet(1) & ". " & _
                            "Sending mail to " & arrRet(3) & IIf(String.IsNullOrEmpty(arrRet(4)), "", " <") & arrRet(4) & IIf(String.IsNullOrEmpty(arrRet(4)), "", ">") & ""
                    WriteMailLog(jString)
                Case "9" ' Job Over
                    WriteMailLog("" & arrRet(1) & " out of " & arrRet(2) & " mails are successfully sent.")
                Case Else              ' Error
                    WriteMailLog("Error :- " & arrRet(1))
                    WriteMailLog("Sending Mail Aborted.")
                    'break;
            End Select
            Return CInt(arrRet(0))
        End Function

        Sub WriteMailLog(ByVal msg As String)
            file.WriteLine(msg)
        End Sub
#End Region

#Region "Send TNA Alert"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function PrepareToSendTNA() As String
            Dim blnSuccess As Boolean

            ' -- Make Send Mail Object ----------------------------------
            RepMail = HttpContext.Current.Session("RepMail")
            ' -----------------------------------------------------------

            ' -- Initialize Mail Object ---------------------------------
            blnSuccess = False
            Try
                blnSuccess = RepMail.PrepareToSend()
            Catch ex As Exception
                PrepareToSendTNA = "1|" & "Could Not initialize Mail Object!"
                Exit Function
            End Try
            HttpContext.Current.Session("RepMail") = RepMail
            ' -----------------------------------------------------------

            ' -- Build Message ------------------------------------------
            If blnSuccess Then
                PrepareToSendTNA = "0|" & Format(RepMail.TotalTNA, "##,##0")
            Else
                PrepareToSendTNA = "1|" & Trim(RepMail.ErrorMessage)
            End If
            ' -----------------------------------------------------------
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function FetchNextTNAAlert() As String
            Dim strReportString As String

            RepMail = HttpContext.Current.Session("RepMail")

            If RepMail.TNALoop < RepMail.TotalTNA Then
                strReportString = RepMail.FetchTNAAlert
                If Trim(strReportString) <> "" Then
                    FetchNextTNAAlert = "0|" & Format(RepMail.TNALoop + 1, "##,##0") _
                        & "|" & Format(RepMail.TotalTNA, "##,##0") _
                        & "|" & strReportString
                Else
                    FetchNextTNAAlert = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                FetchNextTNAAlert = "9|" & Format(RepMail.SuccessTNACount, "##,##0") _
                    & "|" & Format(RepMail.TotalTNA, "##,##0")
            End If
            HttpContext.Current.Session("RepMail") = RepMail
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function GenerateTNAAlertAndSend() As String
            Dim blnSuccess As Boolean
            RepMail = HttpContext.Current.Session("RepMail")

            'Genrate And Send Mail Start
            If RepMail.TNALoop < RepMail.TotalTNA Then
                blnSuccess = RepMail.GenerateTNAAlert_And_Send()
                If blnSuccess And Not RepMail.HasData Then
                    GenerateTNAAlertAndSend = "7|" & "user emailid not exists."
                ElseIf blnSuccess Then
                    RepMail.MoveToNextTNA()
                    GenerateTNAAlertAndSend = "0|" & "mail sent"
                Else
                    RepMail.MoveToNextTNA()
                    GenerateTNAAlertAndSend = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                GenerateTNAAlertAndSend = "9|"
            End If

            'Genrate And Send Mail Start
            HttpContext.Current.Session("RepMail") = RepMail
        End Function

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ProcessMailNoJavascript,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PROCESSMAILNOJAVASCRIPT', ProcessMailNoJavascript, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            
            'Old Method Change For GMAx By Deepak(03July 2015)
            'If bRobot Then sbScript.Append(" GenerateReports();" & vbNewLine)
            'If bRobot Then sbScript.Append(" GenerateAndSendMailCommon();" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
