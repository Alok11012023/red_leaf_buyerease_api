Imports System.Web.Mail
Imports System.Security.Cryptography.X509Certificates
Imports System.Net
Imports System.Net.Security


Namespace BuyerEaseBH

    Public Class SendingMails
        Inherits System.Web.UI.Page

#Region " Send Mail Function "

#Region " Class level Variables & Constructor "
        Private Common As CommonLayer.Common
        Dim ds As DataSet
        Dim strQry, strEmailSuffix, strSMTPHost, strSMTPUser, strSMTPPwd As String
        Dim intSMTPPort As Integer
        Dim blnCopy2Self, blnEnableSSL As Boolean
        Public Sub New(ByVal CommonObject As CommonLayer.Common)
            Common = CommonObject

            ' ---- Get Company Configuration ------------------------
            EmailSuffix = "" : SMTPHost = "localhost" : SMTPPort = "25" : Copy2Self = False
            strQry = "Select EmailSuffix, SMTPHost, SMTPPort, SMTPUser, SMTPPwd, EnableSSL, " & _
                " Copy2Self From CompanyMaster "
            ds = Common.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                EmailSuffix = Trim(ds.Tables(0).Rows(0).Item("EmailSuffix"))
                If Trim(ds.Tables(0).Rows(0).Item("SMTPHost")) <> "" Then SMTPHost = Trim(ds.Tables(0).Rows(0).Item("SMTPHost"))
                If ds.Tables(0).Rows(0).Item("SMTPPort") > 0 Then SMTPPort = ds.Tables(0).Rows(0).Item("SMTPPort")
                SMTPUser = Trim(ds.Tables(0).Rows(0).Item("SMTPUser"))
                SMTPPwd = ds.Tables(0).Rows(0).Item("SMTPPwd")
                Copy2Self = ds.Tables(0).Rows(0).Item("Copy2Self") = 1
                EnableSSL = ds.Tables(0).Rows(0).Item("EnableSSL") = 1
            End If
            ' -------------------------------------------------------
        End Sub
#End Region

#Region " Constants & Declarations "
        Private Property EmailSuffix() As String
            Get
                EmailSuffix = strEmailSuffix
            End Get
            Set(ByVal Value As String)
                strEmailSuffix = Value
            End Set
        End Property
        Private Property SMTPHost() As String
            Get
                SMTPHost = strSMTPHost
            End Get
            Set(ByVal Value As String)
                strSMTPHost = Value
            End Set
        End Property
        Private Property SMTPPort() As Integer
            Get
                SMTPPort = intSMTPPort
            End Get
            Set(ByVal Value As Integer)
                intSMTPPort = Value
            End Set
        End Property
        Private Property SMTPUser() As String
            Get
                SMTPUser = strSMTPUser
            End Get
            Set(ByVal Value As String)
                strSMTPUser = Value
            End Set
        End Property
        Private Property SMTPPwd() As String
            Get
                SMTPPwd = strSMTPPwd
            End Get
            Set(ByVal Value As String)
                strSMTPPwd = Value
            End Set
        End Property
        Private Property EnableSSL() As Boolean
            Get
                EnableSSL = blnEnableSSL
            End Get
            Set(ByVal Value As Boolean)
                blnEnableSSL = Value
            End Set
        End Property
        Private Property Copy2Self() As Boolean
            Get
                Copy2Self = blnCopy2Self
            End Get
            Set(ByVal Value As Boolean)
                blnCopy2Self = Value
            End Set
        End Property
        Private ReadOnly Property MailServiceInstalled() As MailService
            Get
                MailServiceInstalled = MailService.SMTPMail
            End Get
        End Property
        Private Enum MailService
            CDONTS = 1
            SMTPMail = 2
        End Enum
        Private Enum MailFrom
            Sender = 0
            CustomerService = 1
            WebMaster = 2
            Sales = 3
            Accounts = 4
            Testing = 5
            NoReply = 9
            Buyerease = 10
        End Enum
        Private Function MailSender(ByVal MailFrom As MailFrom) As String
            Dim strEmail As String
            If Trim(EmailSuffix) = "" Then Return ""
            Select Case MailFrom
                Case MailFrom.CustomerService
                    strEmail = "CustomerService" & "@" & EmailSuffix
                Case MailFrom.WebMaster
                    strEmail = "WebMaster" & "@" & EmailSuffix
                Case MailFrom.Sales
                    strEmail = "Sales" & "@" & EmailSuffix
                Case MailFrom.Accounts
                    strEmail = "Accounts" & "@" & EmailSuffix
                Case MailFrom.Testing
                    strEmail = "Test-Message" & "@" & EmailSuffix
                Case MailFrom.NoReply
                    strEmail = "No-Reply" & "@" & EmailSuffix
                Case Else
                    If Trim(SMTPUser) = "" Then
                        strEmail = "BuyerEase" & "@" & EmailSuffix
                    Else
                        strEmail = Trim(SMTPUser) & IIf(InStr(SMTPUser, "@") > 0, "", "@" & EmailSuffix)
                    End If
            End Select
            Return strEmail
        End Function
#End Region

#Region " Send Email Via SMTPMail "
        ' Umang 23/Apr/2007
        ' Purpose: Modification
        ' Description: In case the login user is other than BuyerEase, the credentials for the user on Mail server are failing.  Thus changed to "buyerease" as From Address, & login user as "Reply-to"
        Private Function SendAnEmailViaSMTPMail(ByVal Subject As String, ByVal MessageBody As String, ByVal Recipient As String, Optional ByVal Sender As MailFrom = MailFrom.WebMaster, Optional ByVal Attachments As String = "", Optional ByVal SenderEmailID As String = "", Optional ByVal SenderDisplayName As String = "") As Boolean

            If Trim(MailSender(Sender)) = "" Then Return False
            ' ========== Build Mail Message =========================================================================
            Dim Message As New System.Net.Mail.MailMessage
            Dim strEmail As String

            ' ---------- Get Sender's Email Address -----------------------------------
            Dim fromAddress, ReplyAddress As System.Net.Mail.MailAddress

            strEmail = MailSender(Sender)
            If Trim(SenderDisplayName) <> "" Then
                strEmail = Chr(34) & Trim(SenderDisplayName) & Chr(34) & "<" & strEmail & ">"
            End If
            fromAddress = New System.Net.Mail.MailAddress(strEmail)
            If Trim(SenderEmailID) <> "" Then
                ReplyAddress = New System.Net.Mail.MailAddress(SenderEmailID)
                '' Following line added for Indian Inc (they want QR EmailID to come as sender email ID)
                '' Set FromAddress to Sender Email ID (QR EmailID) only if domain name are same
                'If fromAddress.Host = ReplyAddress.Host Then
                '    fromAddress = New System.Net.Mail.MailAddress(SenderEmailID)
                ''    Message.Sender = New System.Net.Mail.MailAddress(SenderEmailID)
                'End If
                If Copy2Self Then Message.Bcc.Add(ReplyAddress)
                Message.ReplyTo = ReplyAddress
            End If
            Message.From = fromAddress
            ' -------------------------------------------------------------------------

            ' ---------- Build Attachments --------------------------------------------
            Dim i As Int16
            Dim strAttachString(), aRow() As String
            Dim MailAttachments As System.Net.Mail.Attachment
            strAttachString = Split(Attachments, Chr(253))
            For i = 0 To strAttachString.Length - 1
                If Trim(strAttachString(i)) = "" Then Continue For
                aRow = Split(Trim(strAttachString(i)), Chr(7))
                If Trim(aRow(0)) = "" Then Continue For

                MailAttachments = New System.Net.Mail.Attachment(aRow(0))
                If aRow.Length > 1 AndAlso Trim(aRow(1)) <> "" Then MailAttachments.Name = Trim(aRow(1))
                Message.Attachments.Add(MailAttachments)
                MailAttachments = Nothing
            Next
            ' -------------------------------------------------------------------------

            Try
                Message.To.Add(Recipient)
                ' On Error GoTo 0
                Message.Subject = Subject
                Message.IsBodyHtml = True
                Message.Body = MessageBody

                ' =======================================================================================================

                ' ---------- Send Message -------------------------------------------------
                Dim smtpClient As System.Net.Mail.SmtpClient
                smtpClient = New System.Net.Mail.SmtpClient(SMTPHost, SMTPPort)
                If Trim(SMTPUser) <> "" Then
                    smtpClient.Credentials = New System.Net.NetworkCredential(SMTPUser, SMTPPwd)
                End If
                smtpClient.EnableSsl = EnableSSL
                ServicePointManager.ServerCertificateValidationCallback = Function(s As Object, certificate As X509Certificate, chain As X509Chain, sslPolicyErrors As SslPolicyErrors) True
                ServicePointManager.SecurityProtocol = CType(48, SecurityProtocolType) Or CType(192, SecurityProtocolType) Or CType(768, SecurityProtocolType) Or CType(3072, SecurityProtocolType)
                '  On Error GoTo ErrFlg
                smtpClient.Send(Message)
                ' On Error GoTo 0
                ' -------------------------------------------------------------------------

                fromAddress = Nothing
                Message = Nothing
                smtpClient = Nothing
                Return True

                Exit Function
            Catch ex As Exception
                'ErrFlg:
                Common.ErrObj.ErrorMessage = Err.Description
            End Try
            Return False
        End Function
        '        Private Function OldSendAnEmailViaSMTPMail(ByVal Subject As String, ByVal Message As String, ByVal Recipient As String, Optional ByVal Sender As MailFrom = MailFrom.WebMaster, Optional ByVal Attachments As String = "", Optional ByVal SenderEmailID As String = "") As Boolean
        '            Dim i As Int16
        '            Dim strAttachString() As String
        '            Dim objCDOMail As New MailMessage, objMailAttach As Object
        '            'The recommended alternative is System.Net.Mail.MailMessage. http://go.microsoft.com/fwlink/?linkid=14202'
        '            objCDOMail.BodyFormat = MailFormat.Html
        '            'The recommended alternative is System.Net.Mail.MailMessage.IsBodyHtml. http://go.microsoft.com/fwlink/?linkid=14202'
        '            If Trim(SenderEmailID) <> "" Then
        '                objCDOMail.From = SenderEmailID
        '            ElseIf Trim(MailSender(Sender)) <> "" Then
        '                objCDOMail.From = MailSender(Sender)
        '            Else
        '                Return False
        '            End If

        '            objCDOMail.To = Recipient
        '            objCDOMail.Subject = Subject
        '            objCDOMail.Body = Message

        '            strAttachString = Split(Attachments, Chr(253))
        '            For i = 0 To strAttachString.Length - 1
        '                If Trim(strAttachString(i)) <> "" Then
        '                    objMailAttach = New MailAttachment(strAttachString(i))
        '                    'The recommended alternative is System.Net.Mail.MailMessage.IsBodyHtml. http://go.microsoft.com/fwlink/?linkid=14202'
        '                    objCDOMail.Attachments.Add(objMailAttach)
        '                    objMailAttach = Nothing
        '                End If
        '            Next

        '            On Error GoTo ErrFlg
        '            ' SmtpMail.SmtpServer = Domain
        '            SmtpMail.Send(objCDOMail)
        '            'System.Web.Mail.MailFormat' is obsolete: 'The recommended alternative is System.Net.Mail.MailMessage.IsBodyHtml. http://go.microsoft.com/fwlink/?linkid=14202'
        '            On Error GoTo 0
        '            objCDOMail = Nothing
        '            Return True
        '            Exit Function
        'ErrFlg:
        '            Return False
        '        End Function
#End Region

#Region " Send Email Via CDONTS "
        Private Function SendAnEmailViaCDONTS(ByVal Subject As String, ByVal Message As String, ByVal Recipient As String, Optional ByVal Sender As MailFrom = MailFrom.WebMaster, Optional ByVal Attachments As String = "", Optional ByVal SenderEmailID As String = "") As Boolean
            Dim i As Int16
            Dim strAttachString(), strTemp() As String
            Dim objCDOMail      'The CDO object

            objCDOMail = Server.CreateObject("CDONTS.NewMail")
            objCDOMail.BodyFormat = 0
            objCDOMail.MailFormat = 0

            If MailSender(Sender) <> "" Then
                objCDOMail.From = MailSender(Sender)
            Else
                If SenderEmailID <> "" Then
                    objCDOMail.From = SenderEmailID
                Else
                    objCDOMail.From = "manpreet@indianinc.com"
                End If
            End If

            objCDOMail.To = Recipient
            objCDOMail.Subject = Subject
            objCDOMail.Body = Message

            strAttachString = Split(Attachments, Chr(253))
            For i = 0 To strAttachString.Length - 1
                strTemp = Split(strAttachString(i), Chr(254))
                If Trim(strTemp(0)) <> "" Then
                    If strTemp.Length > 1 Then
                        objCDOMail.AttachURL(strTemp(0), strTemp(1))
                    ElseIf strTemp.Length > 0 Then
                        objCDOMail.AttachURL(strTemp(0))
                    End If
                End If
            Next

            On Error GoTo ErrFlg
            objCDOMail.Send()
            On Error GoTo 0
            objCDOMail = Nothing

            Return True
            Exit Function
ErrFlg:
            Session("ErrorMessage") = Err.Description
            Return False
        End Function
#End Region

        Private Function SendAnEmail(ByVal Subject As String, ByVal Message As String, ByVal Recipient As String, Optional ByVal Sender As MailFrom = MailFrom.WebMaster, Optional ByVal Attachments As String = "", Optional ByVal SenderEmailID As String = "", Optional ByVal SenderDisplayName As String = "") As Boolean
            Select Case MailServiceInstalled
                Case MailService.CDONTS
                    Return SendAnEmailViaCDONTS(Subject, Message, Recipient, Sender, Attachments, SenderEmailID)
                Case MailService.SMTPMail
                    Return SendAnEmailViaSMTPMail(Subject, Message, Recipient, Sender, Attachments, SenderEmailID, SenderDisplayName)
                Case Else
                    Return False
            End Select
        End Function
#End Region

#Region " Forgotten Password "
        Public Function SendForgottenPasswordMail(ByVal strUserID As String) As Boolean
            Dim strLoginName, strPassword, strEmail, strSubject, strMessage, strAttachments As String

            strQry = " Select UserName, Email, LoginName, Password " & _
                " From UserMaster um " & _
                " where pUserID = '" & strUserID & "' "
            ds = Common.GetData(strQry)

            If ds.Tables(0).Rows.Count < 1 Then Return False

            strLoginName = Trim(Common.DecrypStr("", ds.Tables(0).Rows(0).Item("LoginName"), 50))
            strPassword = Trim(Common.DecrypStr(strLoginName, ds.Tables(0).Rows(0).Item("Password"), 50))
            strEmail = ds.Tables(0).Rows(0).Item("Email")

            strSubject = "Lost your way at BuyerEase"

            strMessage = "<html>"
            strMessage &= "<body>"
            strMessage &= "<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>"
            strMessage &= "<TR>"
            strMessage &= "<TD align='left' valign='top'>"
            strMessage &= "<P align='left'>"
            strMessage &= "<Font face='Arial' size='2'>"
            strMessage &= "Dear <strong>" & ds.Tables(0).Rows(0).Item("UserName") & "</strong>,</Font></p>"

            strMessage &= "<P align='justify'><Font face='Arial' size='2'>" & _
                "This mail is in your mail box because you, or someone else " & _
                " who had registered at our website www.BuyerEase.com, " & _
                " and had supplied this e-mail address, has requested a reminder " & _
                " of his or her login details.</Font></p>"

            strMessage &= "<P align='Left'><Font face='Arial' size='2'>" & _
                "Please note these login details.<br>" & _
                "&nbsp;&nbsp;UserID&nbsp;&nbsp;&nbsp;: <Font color='red'>" & strLoginName & "</Font><br>" & _
                "&nbsp;&nbsp;Password&nbsp;: <Font color='red'>" & strPassword & "</Font><br>" & _
                "</P>"

            strMessage &= "<P align='Left'><Font face='Arial' size='2'>" & _
                "After a successful log in, you may change the password, " & _
                "as well as the e-mail address associated with this user ID, " & _
                "by clicking on your Profile.</P>"


            strMessage &= "<P align='left'>" & _
                "<Font face='Arial' size='2'>Thank you & Regards.</Font><br>" & _
                "<Font face='Arial' size='2'><strong>Customer Service</strong></Font><br>" & _
                "<Font face='Arial' size='2'><strong>BuyerEase</strong></Font><br>" & _
                "</P>"

            If MailServiceInstalled = MailService.SMTPMail Then
                strMessage &= "<a target='_blank' href='http://www.BuyerEase.com'><IMG src='cid:BuyerEaseLogo.gif' hspace='0' vspace='0' alt='BuyerEase' border='0'></a><br>"
            Else
                strMessage &= "<a target='_blank' href='http://www.BuyerEase.com'><IMG src='BuyerEaseLogo.gif' hspace='0' vspace='0' alt='BuyerEase' border='0'></a><br>"
            End If

            strMessage &= "</TD>"
            strMessage &= "</TR>"
            strMessage &= "</TABLE>"
            strMessage &= "</body>"
            strMessage &= "</html>"
            '--------------------------------------------

            strAttachments = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\HomeImages\BuyerEaseLogo.gif"
            If MailServiceInstalled <> MailService.SMTPMail Then strAttachments &= Chr(254) & "BuyerEaseLogo.gif"
            Return SendAnEmail(strSubject, strMessage, strEmail, MailFrom.Buyerease, strAttachments)

            Exit Function
ErrFlg:
            Return False
        End Function
#End Region

#Region "Send Mail "
        Public Function SendMail(ByVal strSenderID As String, ByVal SenderName As String, ByVal strRecipent As String, ByVal strSubject As String, ByVal strBody As String, ByVal strAttachments As String, Optional ByVal AddSignature As Boolean = True, Optional ByVal ReplaceSpecialChar As Boolean = True) As Boolean
            Dim strMessage As String
            ' Dim strAttachFiles As String

            strMessage = "<html>"
            strMessage &= "<body>"
            strMessage &= "<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>"
            strMessage &= "<TR>"
            strMessage &= "<TD align='left' valign='top'>"

            strMessage &= "<P align='justify'><Font face='Arial' size='2'>"
            If ReplaceSpecialChar Then
                strMessage &= Replace(Replace(Replace(Replace(Trim(strBody), "'", "&#39;"), Chr(10), " "), Chr(13), "<br />"), vbNewLine, "<br />")
            Else : strMessage &= strBody
            End If
            strMessage &= "</Font></p>"
            If AddSignature Then
                strMessage &= "<P align='left'>" & _
                    "<Font face='Arial' size='2'>Thanks & Regards.</Font><br>" & _
                    "<Font face='Arial' size='2'><strong> " & Replace(Trim(SenderName), "'", "&#39;") & "</strong></Font>" & _
                    "</P>"
                'strMessage &= "<IMG src='" & Trim(Common.Company.Company.Item("CompanyLogoImage")) & "' hspace='0' vspace='0' alt='IndianInc' border='0'>"
            End If

            strMessage &= "</TD>"
            strMessage &= "</TR>"
            strMessage &= "</TABLE>"
            strMessage &= "</body>"
            strMessage &= "</html>"
            'If strAttachments = "" Then
            '    strAttachFiles = Trim(Common.Company.Company.Item("CompanyLogoImage"))
            'Else
            '    strAttachFiles = Trim(Common.Company.Company.Item("CompanyLogoImage")) & Chr(253) & strAttachments
            'End If

            'If MailServiceInstalled <> MailService.SMTPMail Then strAttachments &= Chr(254) & "BuyerEaseLogo.gif"
            Return SendAnEmail(strSubject, strMessage, strRecipent, MailFrom.Sender, strAttachments, strSenderID, SenderName)

            Exit Function
ErrFlg:
            Return False

        End Function

        Public Function SendMail(ByVal strSubject As String, ByVal strBody As String, ByVal strRecipent As String, ByVal SenderName As String) As Boolean
            Dim strMessage As String

            strMessage = strBody

            strMessage &= "<P align='left'>" & _
                "<Font face='Arial' size='2'>Thanks & Regards.</Font><br>" & _
                "<Font face='Arial' size='2'><strong> " & Replace(Trim(SenderName), "'", "&#39;") & "</strong></Font>" & _
                "</P>"

            Return SendAnEmail(strSubject, strMessage, strRecipent, MailFrom.Sender, "", "", SenderName)

            Exit Function
ErrFlg:
            Return False

        End Function

        Public Function DraftMail(ByVal strSubject As String, ByVal strBody As String, ByVal strAttachment As String, Optional ByVal dtLogDtl As DataTable = Nothing) As String

            If strSubject = "" Or strBody = "" Then Return ""

            Dim iLoop As Integer
            Dim strQry, strpRowID, strNewDtlID As String

            strpRowID = Common.GenerateNewID("EmailLog")
            strQry = "Insert Into EmailLog ( pRowID, LocID, Subject, Body, Attachment, UserID) " & _
                " values ('" & strpRowID & "', " & _
                " '" & Common.ApplicationValues.Item("Location") & "', " & _
                " '" & Replace(Trim(strSubject), "'", "''") & " ', " & _
                " '" & Replace(Trim(strBody), "'", "''") & "', " & _
                " '" & Trim(strAttachment) & "', " & _
                " '" & Common.User.ID & "') "
            If Common.ExecuteQuery(strQry) < 0 Then Return ""

            If IsNothing(dtLogDtl) Then Return strpRowID
            If dtLogDtl.Rows.Count < 1 Then Return strpRowID

            ' ---- Save Email Addresses ---------------------------------------------
            For iLoop = 0 To dtLogDtl.Rows.Count - 1
                strNewDtlID = Common.GenerateNewID("EmailLogDtl")
                strQry = "Insert Into EmailLogDtl ( pRowID, LocID,HdrID,  " & _
                    " UserMasterRowID, AssoHdrRowID, AssoAddressRowID, AssoContactRowID, " & _
                    " Email, SentDt ) " & _
                    " values ( '" & strNewDtlID & "', '" & Common.ApplicationValues.Item("Location") & "', " & _
                    " '" & strpRowID & "', " & _
                    " " & IIf(dtLogDtl.Rows(iLoop).Item("EmailType") < 100 And Trim(dtLogDtl.Rows(iLoop).Item("EmailTypeID")) <> "", "'" & Trim(dtLogDtl.Rows(iLoop).Item("EmailTypeID")) & "'", "null") & ", " & _
                    " " & IIf(dtLogDtl.Rows(iLoop).Item("EmailType") > 100 And dtLogDtl.Rows(iLoop).Item("EmailType") < 200 And Trim(dtLogDtl.Rows(iLoop).Item("EmailTypeID")) <> "", "'" & Trim(dtLogDtl.Rows(iLoop).Item("EmailTypeID")) & "'", "null") & ", " & _
                    " " & IIf(dtLogDtl.Rows(iLoop).Item("EmailType") > 200 And dtLogDtl.Rows(iLoop).Item("EmailType") < 300 And Trim(dtLogDtl.Rows(iLoop).Item("EmailTypeID")) <> "", "'" & Trim(dtLogDtl.Rows(iLoop).Item("EmailTypeID")) & "'", "null") & ", " & _
                    " " & IIf(dtLogDtl.Rows(iLoop).Item("EmailType") > 300 And dtLogDtl.Rows(iLoop).Item("EmailType") < 400 And Trim(dtLogDtl.Rows(iLoop).Item("EmailTypeID")) <> "", "'" & Trim(dtLogDtl.Rows(iLoop).Item("EmailTypeID")) & "'", "null") & ", " & _
                    " '" & Replace(dtLogDtl.Rows(iLoop).Item("EmailAddress"), "'", "''") & "', " & _
                    " getdate() ) "
                If Common.ExecuteQuery(strQry) < 0 Then Return ""
            Next
            ' -----------------------------------------------------------------------
            Return strpRowID
        End Function
#End Region

#Region " Code Archieve "

#Region " Send Temp Mail "
        'Public Sub SendTempMail(ByVal strSubject As String, ByVal strMessage As String, ByVal strMailID As String, Optional ByVal strAttachments As String = "")
        '    strMessage = "<html><body>" & strMessage & "</body></html>"

        '    'strAttachments = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.pathFTP) & "SysImages/mahajanlogo.jpg" & Chr(254) & "mahajanlogo.jpg"
        '    SendAnEmail(strSubject, strMessage, strMailID, "umang@fsltechnologies.com", strAttachments)
        'End Sub
#End Region

#Region " Load Company's Email addresses "
        'Private Function GetRecipientList(ByVal strEmailTypeID As String) As DataTable
        '    Dim strQry As String
        '    If Not IsNumeric(strEmailTypeID) Then
        '        strQry = " Select '" & strEmailTypeID & "' As Email "
        '        ds = DataObject.Core.GetData(strQry)
        '    Else
        '        strQry = " Select SubDescr As Email From SysData22 " & _
        '            " Where GenId = '05' And MainID = '" & strEmailTypeID & "' "
        '        ds = DataObject.Core.GetData(strQry)
        '        If ds.Tables(0).Rows.Count < 1 Then
        '            strQry = " Select '" & DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.EmailAddress) & "' As Email "
        '            ds = DataObject.Core.GetData(strQry)
        '        End If
        '    End If
        '    GetRecipientList = ds.Tables(0)
        'End Function
#End Region

#Region " Activate / Deny a Customer "
        'Public Function ActivateDenyACustomer(ByVal pAssoID As String) As Boolean
        '    Dim strQry, strEmail, strSubject, strMessage, strAttachments As String
        '    Dim strCompanyWebsite, strCompanyEmail, strCompanyName As String

        '    strCompanyWebsite = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.pathWebUrl)
        '    strCompanyEmail = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.EmailAddress)
        '    strCompanyName = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.CompanyName)

        '    strQry = " Select Asso.ContactPerson, Asso.Name, Asso.UserName, Asso.Password, " & _
        '        " Asso.Email, Asso.CustomerType, Asso.recEnable " & _
        '        " From AssoHeader Asso " & _
        '        " Where prowid='" & Trim(pAssoID) & "' "
        '    ds = DataObject.Core.GetData(strQry)

        '    If ds.Tables(0).Rows.Count < 1 Then Return False

        '    strEmail = ds.Tables(0).Rows(0).Item("Email")
        '    strSubject = " " & strCompanyName & " : Your Account is " & IIf(ds.Tables(0).Rows(0).Item("recEnable") = 0, "de-", "") & "activated."


        '    strMessage = "<html>"
        '    strMessage &= "<body>"
        '    strMessage &= "<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>"
        '    strMessage &= "<TR>"
        '    strMessage &= "<TD align='left' valign='top'>"
        '    strMessage &= "<P align='left'>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'>"
        '    strMessage &= "Dear <strong>" & ds.Tables(0).Rows(0).Item("ContactPerson") & "</strong> - <strong>" & ds.Tables(0).Rows(0).Item("Name") & "</strong>,</Font></p>"

        '    If ds.Tables(0).Rows(0).Item("recEnable") = 0 Then
        '        strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '        strMessage &= "We regret to inform you that your account is not accessible with us!"
        '        strMessage &= "</Font></P>"

        '        strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '        strMessage &= "In case, you still wish to access our catalogue, please contact us via the address as listed on our website or mail us at "
        '        strMessage &= "<A href='mailto:" & strCompanyEmail & "?subject=Hello!'>" & strCompanyEmail & "</a>."
        '        strMessage &= "</Font></P>"
        '    Else
        '        strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '        strMessage &= "We have the pleasure to inform you that your account is activated."
        '        strMessage &= "</Font></P>"

        '        strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '        strMessage &= "You can access the catalogue at, "
        '        strMessage &= "<A href='" & strCompanyWebsite & "'>" & strCompanyWebsite & "</a>."
        '        strMessage &= ", using the following <br> "
        '        strMessage &= "&nbsp;&nbsp;&nbsp;&nbsp;User ID : <Strong>" & ds.Tables(0).Rows(0).Item("UserName") & "</Strong><br> "
        '        strMessage &= "&nbsp;&nbsp;&nbsp;&nbsp;Password: <Strong>" & ds.Tables(0).Rows(0).Item("Password") & "</Strong><br> "
        '        strMessage &= "</Font></P>"

        '        '-- Ordering terms & conditions --------------------------
        '        If ds.Tables(0).Rows(0).Item("CustomerType") = 1 Then
        '            strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '            strMessage &= "<Strong>&nbsp;Ordering Terms &amp; Conditions:</Strong><BR>"
        '            strMessage &= "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;a.&nbsp;&nbsp;&nbsp;Minimum Order value is &nbsp;� 250.00<BR>"
        '            strMessage &= "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;b.&nbsp;&nbsp;&nbsp;Price includes carriage within United Kingdom.<BR>"
        '            strMessage &= "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;c.&nbsp;&nbsp;&nbsp;Please allow us two weeks for delivery.<BR>"
        '            strMessage &= "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;d.&nbsp;&nbsp;&nbsp;Payment is against the Proforma Invoice. Proforma Invoice will be submitted to you by fax.&nbsp;<BR>"
        '            strMessage &= "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;e.&nbsp;&nbsp;&nbsp;All Quanitites are in the unit of Case Pack.<BR>"
        '            strMessage &= "</Font></P>"
        '        End If
        '        '---------------------------------------------------------

        '        strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '        strMessage &= "In case, you need any additional information, please contact us via the address as listed on our website or mail us at "
        '        strMessage &= "<A href='mailto:" & strCompanyEmail & "?subject=Hello!'>" & strCompanyEmail & "</a>."
        '        strMessage &= "</Font></P>"
        '    End If

        '    strMessage &= "<P align='left'>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'>Thank you & Regards.</Font>"
        '    strMessage &= "<br>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'><strong>" & DataObject.UserPreferences.Item("UserName") & " </strong></Font>"
        '    strMessage &= "<br>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'><strong>" & strCompanyName & "</strong></Font>"
        '    strMessage &= "</P>"
        '    strMessage &= "</TD>"
        '    strMessage &= "<TD align='left' valign='top' width='1%'>"
        '    strMessage &= "<a href='" & strCompanyWebsite & "'><IMG src='mahajanlogo.jpg' hspace='0' vspace='0' alt='Mahajan Overseas Ltd.' border='0'></a><br>"
        '    strMessage &= "</TD>"
        '    strMessage &= "</TR>"
        '    strMessage &= "</TABLE>"
        '    strMessage &= "</body>"
        '    strMessage &= "</html>"

        '    '--------------------------------------------
        '    strAttachments = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.pathFTP) & "SysImages/mahajanlogo.jpg" & Chr(254) & "mahajanlogo.jpg"
        '    SendAnEmail(strSubject, strMessage, strEmail, strAttachments)
        'End Function
#End Region

#Region " Customer is waiting for activation "
        'Public Function ActivateAwaited(ByVal pAssoID As String) As Boolean
        '    ' Send a mail to Company
        '    Dim strQry, strEmail, strSubject, strMessage, strAttachments As String
        '    Dim strCompanyWebsite, strCompanyEmail, strCompanyName As String

        '    strCompanyWebsite = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.pathWebUrl)
        '    strCompanyEmail = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.EmailAddress)
        '    strCompanyName = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.CompanyName)

        '    strQry = " Select Asso.ContactPerson, Asso.Name, Asso.UserName, Asso.Password, " & _
        '        " Asso.Email, Asso.recEnable " & _
        '        " From AssoHeader Asso " & _
        '        " Where prowid='" & Trim(pAssoID) & "' "
        '    ds = DataObject.Core.GetData(strQry)

        '    If ds.Tables(0).Rows.Count < 1 Then Return False

        '    strSubject = "Customer is awaited for activation."

        '    strMessage = "<html>"
        '    strMessage &= "<body>"
        '    strMessage &= "<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>"
        '    strMessage &= "<TR>"
        '    strMessage &= "<TD align='left' valign='top'>"
        '    strMessage &= "<P align='left'>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'><strong>"
        '    strMessage &= "Attention"
        '    strMessage &= "</strong>,</Font></p>"

        '    strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '    strMessage &= " An application is received as mentioned below <br> "
        '    strMessage &= " &nbsp;&nbsp;&nbsp;&nbsp;Name   : " & ds.Tables(0).Rows(0).Item("ContactPerson") & " <br> "
        '    strMessage &= " &nbsp;&nbsp;&nbsp;&nbsp;Company: " & ds.Tables(0).Rows(0).Item("Name") & " <br> <br>"
        '    strMessage &= "</Font></P>"

        '    strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '    strMessage &= " <a href='" & strCompanyWebsite & "/Masters/AssociateMaster/AssoEntry.aspx?GenTypeID=05&OptionId=301002000&AssoType=1&AssoID=" & pAssoID & "&Mode=0&Param=1|'>To view the details of the customer, please click here.</a>"
        '    strMessage &= "</Font></P>"

        '    strMessage &= "<P align='left'>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'>Thank you & Regards.</Font>"
        '    strMessage &= "<br>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'><strong>" & strCompanyName & "</strong></Font>"
        '    strMessage &= "</P>"
        '    strMessage &= "</TD>"
        '    strMessage &= "<TD align='left' valign='top' width='1%'>"
        '    strMessage &= "<a href='" & strCompanyWebsite & "'><IMG src='mahajanlogo.jpg' hspace='0' vspace='0' alt='Mahajan Overseas Ltd.' border='0'></a><br>"
        '    strMessage &= "</TD>"
        '    strMessage &= "</TR>"
        '    strMessage &= "</TABLE>"
        '    strMessage &= "</body>"
        '    strMessage &= "</html>"

        '    strAttachments = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.pathFTP) & "SysImages/mahajanlogo.jpg" & Chr(254) & "mahajanlogo.jpg"
        '    SendAnEmail("01", strSubject, strMessage, strAttachments)
        'End Function
#End Region

#Region " Order Received "
        'Public Function OrderReceived(ByVal pOrderID As String) As Boolean
        '    ' Send a mail to Company
        '    Dim OCRpt As New BillRptView
        '    Dim strSubject, strMessage, strAttachments As String

        '    strSubject = "Proforma Invoice No. " & pOrderID & " "
        '    strMessage = "<html><body>" & OCRpt.GetProformaInvoiceHTML(pOrderID) & "</body></html>"
        '    OCRpt = Nothing

        '    SendAnEmail("02", strSubject, strMessage, strAttachments)
        'End Function

        'Public Function OrderReceived(ByVal pOrderID As String) As Boolean
        '    ' Send a mail to Company
        '    Dim strFileName As String
        '    'Dim OCRpt As New BillRptView()
        '    'strFileName = OCRpt.GetProformaInvoice(pOrderID)
        '    'OCRpt = Nothing

        '    Dim strQry, strEmail, strSubject, strMessage, strAttachments As String
        '    Dim strCompanyWebsite, strCompanyEmail, strCompanyName, strCompanyContactEmail As String

        '    strCompanyWebsite = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.pathWebUrl)
        '    strCompanyEmail = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.EmailAddress)
        '    strCompanyName = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.CompanyName)
        '    strCompanyContactEmail = GetCompanyContactEmail()

        '    strQry = " Select o.pRowID as OrderConfirmationNumber, o.SystemDt OrderDate, " & _
        '        " o.BillContact, o.BillCompany, ISNULL(c1.MainDescr,'') as BillCountryName, " & _
        '        " ISNULL(c2.MainDescr,'') as ShipCountryName " & _
        '        " From OrderConfirmedHdr o " & _
        '        " Left Join gdCountry c1 On c1.pGenRowID = o.BillCountry " & _
        '        " Left Join gdCountry c2 On c2.pGenRowID = o.ShipCountry " & _
        '        " Where pRowID = '" & pOrderID & "' "
        '    ds = DataObject.Core.GetData(strQry)

        '    If ds.Tables(0).Rows.Count < 1 Then Return False

        '    strEmail = strCompanyContactEmail
        '    strSubject = "OC No. " & ds.Tables(0).Rows(0).Item("OrderConfirmationNumber") & " is recieved."

        '    strMessage = "<html>"
        '    strMessage &= "<body>"
        '    strMessage &= "<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>"
        '    strMessage &= "<TR>"
        '    strMessage &= "<TD align='left' valign='top'>"
        '    strMessage &= "<P align='left'>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'><strong>"
        '    strMessage &= "Attention"
        '    strMessage &= "</strong>,</Font></p>"

        '    strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '    strMessage &= " An Order is received from the customer as mentioned below <br> "
        '    strMessage &= " &nbsp;&nbsp;&nbsp;&nbsp;Name   : <Strong>" & ds.Tables(0).Rows(0).Item("BillContact") & "</Strong><br>"
        '    strMessage &= " &nbsp;&nbsp;&nbsp;&nbsp;Company: <Strong>" & ds.Tables(0).Rows(0).Item("BillCompany") & "</Strong><br>"
        '    strMessage &= " &nbsp;&nbsp;&nbsp;&nbsp;Country: <Strong>" & ds.Tables(0).Rows(0).Item("BillCountryName") & "</Strong><br>"
        '    strMessage &= " &nbsp;&nbsp;&nbsp;&nbsp;OC No. : <Strong>" & ds.Tables(0).Rows(0).Item("OrderConfirmationNumber") & "</Strong><br>"
        '    strMessage &= "<br></Font></P>"

        '    strMessage &= "<P align='justify'><Font face='Arial' color='#466542' size='2'>"
        '    strMessage &= " Please visit Mahajan Studio for more details "
        '    strMessage &= " <a href='" & strCompanyWebsite & "/BackOffice/Orders/ConfirmedOrders.aspx'>Click here to view the details of the order.</a>"
        '    strMessage &= "</Font></P>"

        '    strMessage &= "<P align='left'>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'>Thank you & Regards.</Font>"
        '    strMessage &= "<br>"
        '    strMessage &= "<Font face='Arial' color='#466542' size='2'><strong>" & strCompanyName & "</strong></Font>"
        '    strMessage &= "</P>"
        '    strMessage &= "</TD>"
        '    strMessage &= "<TD align='left' valign='top' width='1%'>"
        '    strMessage &= "<a href='" & strCompanyWebsite & "'><IMG src='mahajanlogo.jpg' hspace='0' vspace='0' alt='Mahajan Overseas Ltd.' border='0'></a><br>"
        '    strMessage &= "</TD>"
        '    strMessage &= "</TR>"
        '    strMessage &= "</TABLE>"
        '    strMessage &= "</body>"
        '    strMessage &= "</html>"

        '    strAttachments = DataObject.Core.ProjectDetails(DataLayer.DataCore.ProjectInfoTypeEnum.pathFTP) & "SysImages/mahajanlogo.jpg" & Chr(254) & "mahajanlogo.jpg"
        '    If Trim(strFileName) <> "" Then
        '        strAttachments &= Chr(253) & strFileName & Chr(254) & "Proforma_Invoice.pdf"
        '    End If

        '    SendAnEmail(strEmail, strSubject, strMessage, strAttachments)
        'End Function
#End Region

#End Region

#Region "Send Mail With Img"
        Public Function SendMail_WithImg(ByVal strSenderID As String, ByVal SenderName As String, ByVal strRecipent As String, ByVal strSubject As String, ByVal strBody As String, ByVal strAttachments As String, Optional ByVal AddSignature As Boolean = True, Optional ByVal ReplaceSpecialChar As Boolean = True) As Boolean
            Dim strMessage As String
            ' Dim strAttachFiles As String

            strMessage = "<html>"
            strMessage &= "<body>"
            strMessage &= "<TABLE cellSpacing='0' cellPadding='1' width='100%' border='0'>"
            strMessage &= "<TR>"
            strMessage &= "<TD align='left' valign='top'>"

            strMessage &= "<P align='justify'><Font face='Arial' size='2'>"
            If ReplaceSpecialChar Then
                strMessage &= Replace(Replace(Replace(Replace(Trim(strBody), "'", "&#39;"), Chr(10), " "), Chr(13), "<br />"), vbNewLine, "<br />")
            Else : strMessage &= strBody
            End If
            strMessage &= "</Font></p>"
            If AddSignature Then
                strMessage &= "<P align='left'>" & _
                    "<Font face='Arial' size='2'>Thanks & Regards.</Font><br>" & _
                    "<Font face='Arial' size='2'><strong> " & Replace(Trim(SenderName), "'", "&#39;") & "</strong></Font>" & _
                    "</P>"
                'strMessage &= "<IMG src='" & Trim(Common.Company.Company.Item("CompanyLogoImage")) & "' hspace='0' vspace='0' alt='IndianInc' border='0'>"
            End If

            strMessage &= "</TD>"
            strMessage &= "</TR>"
            strMessage &= "</TABLE>"
            strMessage &= "</body>"
            strMessage &= "</html>"
            'If strAttachments = "" Then
            '    strAttachFiles = Trim(Common.Company.Company.Item("CompanyLogoImage"))
            'Else
            '    strAttachFiles = Trim(Common.Company.Company.Item("CompanyLogoImage")) & Chr(253) & strAttachments
            'End If

            'If MailServiceInstalled <> MailService.SMTPMail Then strAttachments &= Chr(254) & "BuyerEaseLogo.gif"
            Return SendAnEmailViaSMTPMail_WithImg(strSubject, strMessage, strRecipent, MailFrom.Sender, strAttachments, strSenderID, SenderName)

            Exit Function
ErrFlg:
            Return False

        End Function
        Private Function SendAnEmailViaSMTPMail_WithImg(ByVal Subject As String, ByVal MessageBody As String, ByVal Recipient As String, Optional ByVal Sender As MailFrom = MailFrom.WebMaster, Optional ByVal Attachments As String = "", Optional ByVal SenderEmailID As String = "", Optional ByVal SenderDisplayName As String = "") As Boolean

            If Trim(MailSender(Sender)) = "" Then Return False
            ' ========== Build Mail Message =========================================================================
            Dim Message As New System.Net.Mail.MailMessage
            Dim strEmail As String

            ' ---------- Get Sender's Email Address -----------------------------------
            Dim fromAddress, ReplyAddress As System.Net.Mail.MailAddress

            strEmail = MailSender(Sender)
            If Trim(SenderDisplayName) <> "" Then
                strEmail = Chr(34) & Trim(SenderDisplayName) & Chr(34) & "<" & strEmail & ">"
            End If
            fromAddress = New System.Net.Mail.MailAddress(strEmail)
            If Trim(SenderEmailID) <> "" Then
                ReplyAddress = New System.Net.Mail.MailAddress(SenderEmailID)
                If Copy2Self Then Message.Bcc.Add(ReplyAddress)
                Message.ReplyTo = ReplyAddress
            End If
            Message.From = fromAddress
            ' -------------------------------------------------------------------------

            ' ---------- Build Attachments --------------------------------------------
            Dim htmlView As System.Net.Mail.AlternateView = System.Net.Mail.AlternateView.CreateAlternateViewFromString(MessageBody, Nothing, "text/html")
            Dim i As Int16
            Dim strAttachString(), aRow() As String
            Dim MailAttachments As System.Net.Mail.Attachment
            If Attachments <> "" Then

                strAttachString = Split(Attachments, Chr(7))
                For i = 0 To strAttachString.Length - 1
                    If Trim(strAttachString(i)) = "" Then Continue For
                    aRow = Split(Trim(strAttachString(i)), "|")
                    If aRow.Length > 1 Then
                        If aRow(0) = "" Then Continue For
                        Dim MyImage As System.Net.Mail.LinkedResource
                        MyImage = New System.Net.Mail.LinkedResource(aRow(0), GetImgMimeType(aRow(0)))
                        MyImage.ContentId = aRow(1)
                        MyImage.TransferEncoding = System.Net.Mime.TransferEncoding.Base64
                        htmlView.LinkedResources.Add(MyImage)
                    End If
                Next

            End If
            ' -------------------------------------------------------------------------

            'htmlView.LinkedResources.Add(MyImage)
            On Error GoTo ErrFlg
            Message.To.Add(Recipient)
            On Error GoTo 0
            Message.Subject = Subject
            Message.IsBodyHtml = True
            'Message.Body = MessageBody
            Message.AlternateViews.Add(htmlView)
            ' =======================================================================================================

            ' ---------- Send Message -------------------------------------------------
            Dim smtpClient As System.Net.Mail.SmtpClient

            On Error GoTo ErrFlg
            smtpClient = New System.Net.Mail.SmtpClient(SMTPHost, SMTPPort)
            If Trim(SMTPUser) <> "" Then
                smtpClient.Credentials = New System.Net.NetworkCredential(SMTPUser, SMTPPwd)
            End If
            smtpClient.EnableSsl = EnableSSL
            smtpClient.Send(Message)
            On Error GoTo 0
            ' -------------------------------------------------------------------------

            fromAddress = Nothing
            Message = Nothing
            smtpClient = Nothing
            Return True

            Exit Function
ErrFlg:
            Dim errMsg = Err.Description
            Return False
        End Function
        Private Function GetImgMimeType(ByVal sPath As String) As String
            Dim image As System.Drawing.Image = System.Drawing.Image.FromFile(sPath)
            Dim imgguid As Guid = image.RawFormat.Guid

            For Each codec As System.Drawing.Imaging.ImageCodecInfo In System.Drawing.Imaging.ImageCodecInfo.GetImageDecoders()
                If (codec.FormatID = imgguid) Then
                    Return codec.MimeType
                End If
            Next
            Return "image/unknown"
        End Function
#End Region
    End Class

End Namespace
