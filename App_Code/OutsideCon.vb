Imports Microsoft.VisualBasic
Imports System.Data.SqlClient
Imports System.Web.Mail
Imports System.Net
Imports System.Security.Cryptography.X509Certificates
Imports System.Net.Security

Namespace BuyerEaseBH

    Public Class OutsideCon
        Inherits System.Web.UI.Page

        Public ApplicationInterface, ServerPath, ApplicationPath, WebPath, GlobalWebPath, ErrorMessage As String
        Private gSpecialMessage As String
        Public dtXML, dtRulesNPolicies As DataTable
        Public ds As DataSet
        Public EmailSuffix, SMTPHost, strQry, SMTPUser, SMTPPwd, incommingmailID, outgoingMailID As String
        Public Copy2Self, EnableSSL As Boolean
        Public SMTPPort As Integer

#Region " Database related Functions "
        Private SqlConn As New System.Data.SqlClient.SqlConnection
#End Region

#Region "Preloaded Data"

        Public Sub New(ByVal resInterface As String)
            WebPath = resInterface
            EmailSuffix = "" : SMTPHost = "localhost" : SMTPPort = "25" : Copy2Self = False
            'strQry = "Select EmailSuffix, SMTPHost, SMTPPort, SMTPUser, Isnull(SMTPPwd,'') As SMTPPwd, EnableSSL,Isnull(IncommingMailID,'') As IncommingMailID,Isnull(OutgoingMailId,'') As OutgoingMailId, " & _
            '    " Copy2Self From CompanyMaster "

            strQry = "Select EmailSuffix, SMTPHost, SMTPPort, SMTPUser, Isnull(SMTPPwd,'') As SMTPPwd, EnableSSL, " & _
                  " Copy2Self From CompanyMaster "

            ds = GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                EmailSuffix = Trim(ds.Tables(0).Rows(0).Item("EmailSuffix"))
                If Trim(ds.Tables(0).Rows(0).Item("SMTPHost")) <> "" Then SMTPHost = Trim(ds.Tables(0).Rows(0).Item("SMTPHost"))
                If ds.Tables(0).Rows(0).Item("SMTPPort") > 0 Then SMTPPort = ds.Tables(0).Rows(0).Item("SMTPPort")
                SMTPUser = Trim(ds.Tables(0).Rows(0).Item("SMTPUser"))
                SMTPPwd = ds.Tables(0).Rows(0).Item("SMTPPwd")
                Copy2Self = ds.Tables(0).Rows(0).Item("Copy2Self") = 1
                EnableSSL = ds.Tables(0).Rows(0).Item("EnableSSL") = 1
                ''incommingmailID = Trim(ds.Tables(0).Rows(0).Item("IncommingMailID"))
                ''outgoingMailID = Trim(ds.Tables(0).Rows(0).Item("OutgoingMailId"))
            End If
            InitCodeLogic()
        End Sub

#End Region

#Region " SQL Connection "
        '=========================================Connect with company Database=========================
        '===============================================================================================
        Public Function MakeConnectionFRomOutSide(ByVal strDataXML As String) As Boolean
            ErrorMessage = ""
            ' If Trim(LocationID) <> "" Then Return MakeTgtConnection(LocationID)

            Dim dsSystem As New DataSet
            Dim ds As New DataSet
            Dim dt As New DataTable
            Dim dr As DataRow
            Dim DBServerName, DBUser, DBPassword, DBName, ServerUserName, ServerPassword, ServerDomain As String
            ServerUserName = "" : ServerPassword = "" : ServerDomain = ""

            If SqlConn.State = ConnectionState.Open Then Return True

            ' ------ Read DB String -------------------------------------------------------------------------
            Try
                'strDataXML = HttpContext.Current.Request.PhysicalApplicationPath & "sysFiles\"
                strDataXML = HttpContext.Current.Request.PhysicalApplicationPath & "sysFiles\"
                dsSystem = FillFromXML(strDataXML & "DataAuthentication.xml", IO.FileAccess.Read)
                DBUser = Trim(DecrypStr("", dsSystem.Tables(0).Rows(0).Item("UserName"), 50))
                DBServerName = Trim(DecrypStr(DBUser, dsSystem.Tables(0).Rows(0).Item("Server"), 50))
                DBPassword = Trim(DecrypStr(DBUser, dsSystem.Tables(0).Rows(0).Item("Password"), 50))
                DBName = Trim(DecrypStr(DBUser, dsSystem.Tables(0).Rows(0).Item("DataBaseName"), 50))
                'DBPoolSize = IIf(dsSystem.Tables(0).Rows(0).Item("DBPoolSize") <> "", dsSystem.Tables(0).Rows(0).Item("DBPoolSize"), 200)
                If (Not dsSystem.Tables(0).Rows(0).Item("ServerUserName") Is Nothing) Then
                    ServerUserName = Trim(DecrypStr(DBUser, dsSystem.Tables(0).Rows(0).Item("ServerUserName"), 50))
                    ServerPassword = Trim(DecrypStr(DBUser, dsSystem.Tables(0).Rows(0).Item("ServerPassword"), 50))
                    ServerDomain = Trim(DecrypStr(DBUser, dsSystem.Tables(0).Rows(0).Item("ServerDomain"), 50))
                End If
                If Trim(ServerPath) = "" Then ServerPath = ApplicationPath
            Catch ex As Exception
                Return False
            End Try
            ' -----------------------------------------------------------------------------------------------

            ' ------ Connect to Database --------------------------------------------------------------------
            Try
                SqlConn = New System.Data.SqlClient.SqlConnection("Data source=" & DBServerName & ";uid=" & DBUser & ";pwd=" & DBPassword & ";initial catalog=" & DBName & ";Max Pool Size=512;Min Pool Size=8;")
                SqlConn.Open()
            Catch ex As Exception
                ErrorMessage = ex.Message
                Return False
            End Try
            ' -----------------------------------------------------------------------------------------------


            Return True
        End Function
        Public Function FillFromXML(ByVal xmlFilename As String, Optional ByVal ioAccess As IO.FileAccess = IO.FileAccess.ReadWrite) As DataSet
            Dim ds As New DataSet
            Dim fsReadXml As New System.IO.FileStream _
                   (xmlFilename, System.IO.FileMode.Open, ioAccess)
            ' Create an XmlTextReader to read the file.
            Dim myXmlReader As New System.Xml.XmlTextReader(fsReadXml)
            ' Read the XML document into the DataSet.
            ds.ReadXml(myXmlReader)
            ' Close the XmlTextReader
            myXmlReader.Close()
            FillFromXML = ds
        End Function
#End Region

#Region " Cryptography "
        Public Function EncrypStr(ByVal SrcKey As String, ByVal SrcStr As String, ByVal N As Integer) As String
            Dim Start_No As Integer, i As Integer, y As Integer, z As Integer, l As Integer
            Start_No = 0
            For i = 1 To Len(SrcKey)
                Start_No = Start_No + Asc(Mid(SrcKey, i, 1)) * i
            Next
            Start_No = Start_No Mod 255
            SrcStr = Left(Trim(SrcStr) + Space(N), N)
            EncrypStr = ""
            Randomize(Start_No)
            For i = 1 To N
                y = Asc(Mid(SrcStr, i, 1))
                l = Int(Rnd(-1) * 123)
                z = (l + y) Mod 255
                EncrypStr = EncrypStr + Chr(z)
            Next
        End Function
        Public Function DecrypStr(ByVal SrcKey As String, ByVal SrcStr As String, ByVal N As Integer) As String
            Dim Start_No As Integer, i As Integer, y As Integer, z As Integer, l As Integer
            SrcStr = Mid(SrcStr & Space(N), 1, N)
            Start_No = 0
            For i = 1 To Len(SrcKey)
                Start_No = Start_No + Asc(Mid(SrcKey, i, 1)) * i
            Next
            Start_No = Start_No Mod 255
            DecrypStr = ""
            Randomize(Start_No)
            For i = 1 To N
                y = Asc(Mid(SrcStr, i, 1))
                l = Int(Rnd(-1) * 123)
                z = (y + 255 - l) Mod 255
                DecrypStr = DecrypStr + Chr(z)
            Next
        End Function
#End Region

#Region "Get Company Location code"
        Public Function Location(ByVal stsSysInfoXLM As String) As String
            Dim dsSystem As New DataSet
            Dim strValue As String

            dsSystem = FillFromXML(stsSysInfoXLM & "\bin\frontline.license", IO.FileAccess.Read)

            ' --- Validate & Set Location ----------------------
            strValue = Trim(DecrypStr("FSL Software Technologies Ltd", dsSystem.Tables(0).Rows(0).Item("Location"), 3))


            Return strValue
        End Function
#End Region

#Region "New pRowID For Table"
        Public Function GenerateNewID(ByVal Table As String, Optional ByVal PrimaryField As String = "pRowID", Optional ByRef GLocation As String = "") As String
            Dim ds As New DataSet
            ds = GetData("select ISNULL(MAX(" & PrimaryField & "),'') from " & Table & " where LocID ='" & GLocation & "'")
            GenerateNewID = GLocation & Right("0000000000" & (Val(Mid(ds.Tables(0).Rows(0).Item(0), GLocation.Length + 1)) + 1), 10 - GLocation.Length)
            Return GenerateNewID
        End Function
#End Region

#Region " Execute SQL Commands "
        Public Function GetData(ByVal Queries As String) As System.Data.DataSet
            Dim dataSet As New DataSet
            Dim intLoop As Integer
            Dim QryArray() As String
            Dim SqlQuery As String

            Dim lcmd As New System.Data.SqlClient.SqlCommand
            Dim lda As New System.Data.SqlClient.SqlDataAdapter(lcmd)
            If SqlConn.State = ConnectionState.Closed Then
                MakeConnectionFRomOutSide(WebPath)
            End If
            QryArray = Split(Queries, Chr(253))
            For intLoop = 0 To QryArray.Length - 1
                SqlQuery = QryArray(intLoop)
                lcmd.CommandText = SqlQuery
                lcmd.Connection = SqlConn
                Try
                    lda.Fill(dataSet, "Table" & intLoop)
                Catch ex As Exception
                    ErrorMessage = "Error in GetData|" & ex.Message & "|" & SqlQuery
                    Return Nothing
                End Try
            Next
            lcmd = Nothing
            GetData = dataSet
            Return GetData
        End Function
        Public Function ExecuteQuery(ByVal Query As String) As Boolean
            Dim command As New System.Data.SqlClient.SqlCommand
            If SqlConn.State = ConnectionState.Closed Then
                MakeConnectionFRomOutSide(WebPath)
            End If
            Try
                command.CommandText = Query
                command.Connection = SqlConn
                command.ExecuteNonQuery()
            Catch ex As Exception
                Return False
                Exit Function
            End Try
            Return True
        End Function
#End Region

#Region "Mail function"

        Public Enum MailFrom
            Sender = 0
            CustomerService = 1
            WebMaster = 2
            Sales = 3
            Accounts = 4
            Testing = 5
            NoReply = 9
            Buyerease = 10
        End Enum
        Public Function MailSender(ByVal MailFrom As MailFrom) As String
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
        Public Function SendAnEmailViaSMTPMail(ByVal Subject As String, ByVal MessageBody As String, ByVal Recipient As String, Optional ByVal Sender As MailFrom = MailFrom.WebMaster, Optional ByVal Attachments As String = "", Optional ByVal SenderEmailID As String = "", Optional ByVal SenderDisplayName As String = "") As Boolean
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
                'On Error GoTo ErrFlg
                Message.To.Add(Recipient)
                'On Error GoTo 0
                Message.Subject = Subject
                Message.IsBodyHtml = True
                Message.Body = MessageBody

                ' =======================================================================================================

                ' ---------- Send Message -------------------------------------------------
                Dim smtpClient As System.Net.Mail.SmtpClient

                'On Error GoTo ErrFlg
                smtpClient = New System.Net.Mail.SmtpClient(SMTPHost, SMTPPort)
                If Trim(SMTPUser) <> "" Then
                    smtpClient.Credentials = New System.Net.NetworkCredential(SMTPUser, SMTPPwd)
                End If
                smtpClient.EnableSsl = EnableSSL
                ServicePointManager.ServerCertificateValidationCallback = Function(s As Object, certificate As X509Certificate, chain As X509Chain, sslPolicyErrors As SslPolicyErrors) True
                ServicePointManager.SecurityProtocol = CType(48, SecurityProtocolType) Or CType(192, SecurityProtocolType) Or CType(768, SecurityProtocolType) Or CType(3072, SecurityProtocolType)
                smtpClient.Send(Message)
                ' On Error GoTo 0
                ' -------------------------------------------------------------------------

                fromAddress = Nothing
                Message = Nothing
                smtpClient = Nothing
                Return True

                ' Exit Function
            Catch ex As Exception
                'ErrFlg:
                Dim errMsg = Err.Description
                Return False
            End Try
        End Function
#End Region

#Region "check Rule and policies"

        Public Sub InitCodeLogic()
            Dim strSQL As String
            ' --- Load Rules & Policies -------------------------------------------
            strSQL = " Select sys.GenID +'~'+ sys.MainID +'~'+ sys.SubID As RulesNPoliciesID, " & _
                " sys.MainDescr As ModuleDs, sys.SubDescr As RulesNPoliciesDs, " & _
                " ISNULL(ur.numVal2,sys.numVal2) As RulesNPoliciesValue " & _
                " From sysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                " Where sys.GenID = '79' " & _
                " Order by RulesNPoliciesID "
            ' ---------------------------------------------------------------------
            ds = GetData(strSQL)
            dtRulesNPolicies = ds.Tables(0)
        End Sub
        Public Function GetRulesNPolicies(ByVal RulesNPoliciesID As String) As String
            Dim dr() As DataRow
            dr = dtRulesNPolicies.Select("RulesNPoliciesID = '" & RulesNPoliciesID & "' ")
            If dr.Length < 1 Then Return 0
            Return Trim(dr(0).Item("RulesNPoliciesValue"))
        End Function

#End Region
#Region "Fill cbo"
        Public Sub FillCountry(ByVal cboCountry As DropDownList, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "")
            Dim strQry As String
            Dim ds As DataSet

            strQry = " select pGenRowID as pRowID , ISNULL(MainDescr,'') As MainDescr,1 as recType From GenMst Where GenID = '185' And recEnable=1"
            strQry &= "             UNION           " & _
                    " select  '' as pRowID , '" & strNoneItem & "' As MainDescr, 0 as recType From GenMst Where GenID = '185' And recEnable=1 "
            strQry &= " Order By recType, MainDescr "

            ds = GetData(strQry)
            FillDropDown(cboCountry, ds.Tables(0))
        End Sub
        Public Sub FillDropDown(ByVal cboObj As DropDownList, ByVal dtCboVal As DataTable, Optional ByVal DsCol As Int16 = 1)
            Dim intLoop As Integer
            cboObj.Items.Clear()
            For intLoop = 0 To dtCboVal.Rows.Count - 1
                Add2DropDown(cboObj, dtCboVal.Rows(intLoop).Item(DsCol), dtCboVal.Rows(intLoop).Item(IIf(DsCol = 1, 0, 1)))
            Next
        End Sub
        Public Sub Add2DropDown(ByVal cboObj As DropDownList, ByVal strText As String, ByVal strValue As String)
            Dim litem As ListItem
            litem = New ListItem
            litem.Text = strText
            litem.Value = strValue
            cboObj.Items.Add(litem)
        End Sub
        Public Sub FindDropDown(ByVal cboObj As DropDownList, ByVal strCboVal As String)
            If Not IsNothing(cboObj.Items.FindByValue(strCboVal)) Then
                cboObj.SelectedValue = strCboVal
                '    cboObj.Items.FindByValue(strCboVal).Selected = True
            End If
        End Sub
#End Region
    End Class


End Namespace