Imports System.Web.Mail
Imports System.Net
Imports System.Security.Cryptography.X509Certificates
Imports System.Net.Security

Public Class MailCampaignSend

#Region " Class level Variables & Constructor "
    Private Common As CommonLayer.Common
    Private ds As DataSet
    Private strQry, strErrorMessage, strCampaignID As String
    Public Sub New(ByVal CommonObject As CommonLayer.Common)
        Common = CommonObject
    End Sub
    Protected Overrides Sub Finalize()
        Message = Nothing
        smtpClient = Nothing
        MyBase.Finalize()
    End Sub
    Public ReadOnly Property ContactLoop() As Integer
        Get
            ContactLoop = intContactLoop
        End Get
    End Property
    Public ReadOnly Property SuccessCount() As Integer
        Get
            SuccessCount = intSuccessCount
        End Get
    End Property
    Public ReadOnly Property TotalContacts() As Integer
        Get
            TotalContacts = dtContact.Rows.Count
        End Get
    End Property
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
    Private strEmailSuffix, strSMTPHost, strSMTPUser, strSMTPPwd As String
    Private intSMTPPort As Integer
    Private blnCopy2Self, blnEnableSSL As Boolean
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
        strEmailSuffix = "" : strSMTPHost = "localhost" : strSMTPUser = "" : strSMTPPwd = ""
        intSMTPPort = "25" : blnCopy2Self = False : blnEnableSSL = False
        ' -------------------------------------------------------

        ' ---- Get Company Configuration ------------------------
        strQry = "Select EmailSuffix, SMTPHost, SMTPPort, SMTPUser, SMTPPwd, EnableSSL, " & _
            " Copy2Self From CompanyMaster "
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
        End If
        ' -------------------------------------------------------
    End Sub
#End Region

#Region " Draft a Mail "
    Private dtMail, dtContact As DataTable
    Private Message As New System.Net.Mail.MailMessage
    Private Function DraftMail() As Boolean

        ' ==== Build Mail Message =============================================
        Message = New System.Net.Mail.MailMessage

        ' --- Get Sender's Email Address ------------------------
        Message.From = New System.Net.Mail.MailAddress(Trim(dtMail.Rows(0).Item("FromEmailID")))
        If blnCopy2Self Then Message.Bcc.Add(Message.From)
        If Trim(dtMail.Rows(0).Item("ReplyEmailID")) <> "" Then
            Message.ReplyTo = New System.Net.Mail.MailAddress(Trim(dtMail.Rows(0).Item("ReplyEmailID")))
        End If
        ' -------------------------------------------------------

        ' --- Write Mail ----------------------------------------
        Message.Subject = Trim(dtMail.Rows(0).Item("Subject"))
        Message.IsBodyHtml = True
        Message.Body = Trim(dtMail.Rows(0).Item("CampaignBody"))
        ' -------------------------------------------------------

        ' --- Add Attachments -----------------------------------
        If Trim(dtMail.Rows(0).Item("AttachmentFile")) <> "" Then
            Dim strAttactment As String
            strAttactment = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                & "CampaignAttachments\" & Trim(dtMail.Rows(0).Item("AttachmentFile"))

            Dim MailAttachments As System.Net.Mail.Attachment
            MailAttachments = New System.Net.Mail.Attachment(strAttactment)
            Message.Attachments.Add(MailAttachments)
            MailAttachments = Nothing
        End If
        ' -------------------------------------------------------

        ' ======================================================================

        Return True
    End Function
    Private Function LoadCampaign(ByVal str0SentCampaignID As String) As Boolean
        strCampaignID = str0SentCampaignID
        ' ==== Load Campaign Configuration ====================================
        ' ---- Send Campaign Settings ---------------------------
        strQry = "Select sc.pRowID, sc.FromEmailID, sc.ReplyEmailID, sc.Subject, sc.AttachmentFile, " & _
            " ISNULL(sc.CampaignID,'') As CampaignID, ISNULL(cl.CampaignTitle,'') As CampaignName, " & _
            " ISNULL(cl.CampaignBody,'') As CampaignBody, " & _
            " ISNULL(sc.MailingListID,'') As MailingListID, ISNULL(ml.MailingListName,'') As MailingListName, " & _
            " ISNULL((Select Count(*) From CampaignMailingListDtl mld Where mld.MailingListID = ml.pRowID),0) As MailingListCount " & _
            " From CampaignSent sc " & _
            " Left Join CampaignList cl on cl.pRowID = sc.CampaignID " & _
            " Left Join CampaignMailingListHdr ml on ml.pRowID = sc.MailingListID " & _
            " Where sc.pRowID = '" & str0SentCampaignID & "' "
        ' -------------------------------------------------------
        ' ---- Mailing List Contacts ----------------------------
        strQry &= "         " & Chr(253) & "            " & _
            " Select mlD.pRowID, mlD.DisplayName, mlD.CompanyName, mlD.Phone, mlD.EmailID, " & _
            " mlD.Mobile, mlD.Fax, mlD.Address, mlD.Keywords, " & _
            " mlD.recEnable, 0 as RemoveFlag, 0 as recDirty " & _
            " From CampaignSent sc " & _
            " Inner Join CampaignMailingListDtl mlD on mld.MailingListID = sc.MailingListID " & _
            "                   And lTrim(rTrim(mlD.EmailID)) <> '' And mld.recEnable = 1 " & _
            " Where sc.pRowID = '" & str0SentCampaignID & "' "
        ' -------------------------------------------------------
        ds = Common.GetData(strQry)
        dtMail = ds.Tables(0)
        dtContact = ds.Tables(1)
        ' ======================================================================

        ' ---- Validate Data -----------------------------------
        If dtMail.Rows.Count < 1 Then
            ErrorMessage = "Could not load Campaign Details!"
            Return False
        End If
        If dtContact.Rows.Count < 1 Then
            ErrorMessage = "No Email Address(es) are specified in the selected Mailing List!"
            Return False
        End If
        If Trim(dtMail.Rows(0).Item("Subject")) = "" Then
            ErrorMessage = "Cannot execute mail campaign without a Subject!"
            Return False
        End If
        If Trim(dtMail.Rows(0).Item("FromEmailID")) = "" Then
            ErrorMessage = "Cannot execute mail campaign without Sender's Email Address!"
            Return False
        End If
        If Trim(dtMail.Rows(0).Item("CampaignBody")) = "" Then
            ErrorMessage = "Cannot execute mail campaign without any Contents!"
            Return False
        End If
        ' -------------------------------------------------------

        Return True
    End Function
#End Region

#Region " Send An Email "
    Private Function SendAnEmail(ByVal Recipient As String) As Boolean

        If IsNothing(Message) Then Return False
        If IsNothing(smtpClient) Then Return False

        ' --- Send Message --------------------------------------
        Try
            ' Set Recipient
            If Trim(Recipient) = "" Then Return False
            Message.To.Clear()
            Message.To.Add(Recipient)

            ' Send Message
            smtpClient.Send(Message)

        Catch ex As Exception
            ErrorMessage = ex.Message
            Return False
        End Try
        ' -------------------------------------------------------

        Return True
    End Function
#End Region

#Region " Run Mail Campaign "
    Public intContactLoop, intSuccessCount As Integer
    Public Function StartCampaign(ByVal strSentCampaignID As String, Optional ByVal intStartMailCampaignFrom As Integer = 0) As Boolean

        ' ---- Load Campaign ------------------------------------
        If Not LoadCampaign(strSentCampaignID) Then Return False
        ' -------------------------------------------------------

        ' ---- Draft Mail ---------------------------------------
        If Not DraftMail() Then Return False
        ' -------------------------------------------------------

        ' ---- SMTP Authentication ------------------------------
        If Not LogonToSMTP() Then Return False
        ' -------------------------------------------------------

        intContactLoop = intStartMailCampaignFrom : intSuccessCount = 0

        Return True
    End Function
    Public Function FetchRecipient() As String
        FetchRecipient = ""
        Try
            If intContactLoop < dtContact.Rows.Count Then
                FetchRecipient = Trim(dtContact.Rows(intContactLoop).Item("CompanyName")) _
                    & "|" & Trim(dtContact.Rows(intContactLoop).Item("DisplayName")) _
                    & "|" & Trim(dtContact.Rows(intContactLoop).Item("EmailID"))
            End If
        Catch ex As Exception
            ErrorMessage = ex.Message
            FetchRecipient = ""

        End Try
    End Function
    Public Function SendMail() As Boolean
        Try
            If intContactLoop < dtContact.Rows.Count Then
                SendMail = SendAnEmail(dtContact.Rows(intContactLoop).Item("EmailID"))
                If SendMail Then intSuccessCount += 1
                intContactLoop += 1
            End If
        Catch ex As Exception
            ErrorMessage = ex.Message
            SendMail = False
        End Try
    End Function
    Public Sub StopCampaign()
        If intSuccessCount < 1 Then Exit Sub
        strQry = " Update CampaignSent set " & _
            " SentMailCount = " & intSuccessCount & ", " & _
            " SentDt=getdate(), SentUserID='" & Common.User.ID & "' " & _
            " Where pRowID='" & strCampaignID & "' "
        Common.ExecuteQuery(strQry)

        Message = Nothing
        smtpClient = Nothing
    End Sub
#End Region

End Class
