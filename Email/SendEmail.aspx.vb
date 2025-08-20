Namespace BuyerEaseBH

    Partial Class SendEmail
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public Dataset As DataSet
        Public dtMailDtl, dtLogDtl As DataTable
        Public strOptionID, strpRowID, strAuditLog, strEmailError As String
        Public intOpenMode, intMode, intDtFormat, intSaveSuccess, intMailCount As Integer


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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(SendEmail))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            intSaveSuccess = 0

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intMode = Val(Request("Mode"))
            strpRowID = Trim(Request("pRowID"))
            intOpenMode = Val(Request("OpenMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)

            ErrorCode2Msg()

            btnSend.Attributes.Add("onclick", "return CallSubmit()")

            Me.Title = "Send Email"

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' -- Load Mail Details -------------------------------
            strQry = " Select ISNULL(el.pRowID,'') as pRowID, ISNULL(el.Subject,'') as Subject, " & _
                " ISNULL(el.Body,'') as Body, ISNULL(el.Attachment,'') as Attachment, " & _
                " el.SentDt, ISNULL(el.UserID,'') as UserID, ISNULL(um.UserName,'') as SenderName, " & _
                " ISNULL(um.Email,'') as SenderID " & _
                " From EmailLog el " & _
                " Left join UserMaster um on um.pUserID = el.UserID " & _
                " Where pRowID = '" & strpRowID & "'"

            strQry &= "            " & Chr(253) & "            " & _
                " Select ca.pRowID, 300 + Convert(int,ah.AssociateTypeID) as EmailType, ISNULL(ac.pRowID,'') as EmailTypeID, " & _
                " ISNULL(ac.DisplayName,'') +' - '+ ISNULL(ah.DisplayName,'') +' ('+ sys.SubDescr +', '+ sysA.SubDescr +')'  as EmailTypeDescr, " & _
                " ISNULL(ac.Email,'') As EmailAddress, Convert(int,ah.AssociateTypeID) As AssoType, 3 As DetailType, 0 As RemoveFlag " & _
                " From EmailLogDtl ca " & _
                " Inner Join AssoContact ac on ac.pRowID = ca.AssoContactRowID " & _
                " Inner Join AssoHeader ah on ah.pRowID = ac.AssoID " & _
                " Inner join sysData22 sys On sys.GenID = '31' And sys.SubID = ah.AssociateTypeID " & _
                " Inner join sysData22 sysA On sysA.GenID = '34' And sysA.MainID = ah.AssociateTypeID And sysA.SubID = ac.ContType " & _
                " Where ca.HdrID = '" & strpRowID & "' And ac.Email <> '' " & _
                "               UNION               " & _
                " Select ca.pRowID, 0 as EmailType, ISNULL(um.pUserID,'') as EmailTypeID, " & _
                " um.UserName as DisplayName, um.Email As EmailAddress, 0 As AssoType, 0 As DetailType, 0 As RemoveFlag " & _
                " From EmailLogDtl ca " & _
                " Inner Join userMaster um on um.pUserID = ca.UserMasterRowID " & _
                " Where ca.HdrID = '" & strpRowID & "' And um.Email <> '' " & _
                " Order by ca.pRowID "
            ' ----------------------------------------------------
            'strQry &= "            " & Chr(253) & "            " & _
            '    " Select * from EmailLogDtl Where 1=2 "
            ' -- End Mail Details --------------------------------

            Dataset = CommonFxn.GetData(strQry)
            dtMailDtl = Dataset.Tables(0)
            dtLogDtl = Dataset.Tables(1)
            If dtMailDtl.Rows.Count < 1 Then Return False


            strQry = Chr(13) & Chr(13) & "Thank you & Regards." & Chr(13) _
                & Trim(dtMailDtl.Rows(0).Item("SenderName"))
            If InStr(dtMailDtl.Rows(0).Item("Body"), strQry) < 1 Then
                dtMailDtl.Rows(0).Item("Body") &= strQry
            End If

            '--- Set Mode -------------------------------------
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6)), 2, 0)
            btnSend.Visible = intMode <> 0
            '--------------------------------------------------

            Return True
        End Function
        Private Function LoadEmailLogDetails() As DataTable

        End Function
#End Region

#Region " Save Data "
        Protected Sub btnSend_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSend.ServerClick
            Dim i As Integer
            Dim Qry, strNewID, strAttachments As String
            Dim blnMailSent As Boolean

            intMailCount = 0

            If dtMailDtl.Rows(0).Item("Subject") = "" _
                    Or dtMailDtl.Rows(0).Item("Body") = "" _
                    Or dtMailDtl.Rows(0).Item("SenderName") = "" Then
                ErrorCode2Msg("Cannot send blank Email")
                Exit Sub
            End If

            '--Get Email ids---------------------------------
            dtMailDtl.Rows(0).Item("Body") = Trim(Request("txtBody"))
            If Not GetAddressDetails() Then Exit Sub
            '------------------------------------------------

            Dim MailObject As New SendingMails(CommonFxn)
            'Send Mail on above Addresses
            If Trim(dtMailDtl.Rows(0).Item("Attachment")) = "" Then
                strAttachments = ""
            Else
                strAttachments = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & dtMailDtl.Rows(0).Item("Attachment")
            End If

            strEmailError = ""
            '-- Insert EmailLogDtl Information --------------
            For i = 0 To dtLogDtl.Rows.Count - 1
                blnMailSent = True
                If Val(dtLogDtl.Rows(i).Item("RemoveFlag")) = 0 Then
                    blnMailSent = MailObject.SendMail(Trim(dtMailDtl.Rows(0).Item("SenderID")), Trim(dtMailDtl.Rows(0).Item("SenderName")), Trim(dtLogDtl.Rows(i).Item("EmailAddress")), Trim(dtMailDtl.Rows(0).Item("Subject")), Trim(dtMailDtl.Rows(0).Item("Body")), strAttachments, False)
                End If
                'blnMailSent = MailObject.SendMail(Trim(dtMailDtl.Rows(0).Item("SenderID")), Trim(dtMailDtl.Rows(0).Item("SenderName")), Trim(dtLogDtl.Rows(i).Item("EmailAddress")), Trim(dtMailDtl.Rows(0).Item("Subject")), Trim(dtMailDtl.Rows(0).Item("Body")), strAttachments, False)
                If Not blnMailSent Then
                    If Trim(CommonFxn.ErrObj.ErrorMessage) <> "" Then strEmailError = CommonFxn.ErrObj.ErrorMessage
                    intSaveSuccess = -1
                Else
                    If Val(dtLogDtl.Rows(i).Item("RemoveFlag")) = 0 Then
                        intMailCount += 1
                    End If
                    If Trim(dtLogDtl.Rows(i).Item("pRowID")) = "" Then
                        If Trim(dtLogDtl.Rows(i).Item("EmailAddress")) <> "" And Val(dtLogDtl.Rows(i).Item("RemoveFlag")) = 0 Then  ' Insert
                            strNewID = CommonFxn.GenerateNewID("EmailLogDtl")
                            Qry = "Insert Into EmailLogDtl ( pRowID, LocID,HdrID,  " & _
                                " UserMasterRowID, AssoHdrRowID, AssoAddressRowID, AssoContactRowID, " & _
                                " Email, SentDt ) " & _
                                " values ( '" & strNewID & "', " & _
                                " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', " & _
                                " " & IIf(dtLogDtl.Rows(i).Item("EmailType") < 100 And Trim(dtLogDtl.Rows(i).Item("EmailTypeID")) <> "", "'" & Trim(dtLogDtl.Rows(i).Item("EmailTypeID")) & "'", "null") & ", " & _
                                " " & IIf(dtLogDtl.Rows(i).Item("EmailType") > 100 And dtLogDtl.Rows(i).Item("EmailType") < 200 And Trim(dtLogDtl.Rows(i).Item("EmailTypeID")) <> "", "'" & Trim(dtLogDtl.Rows(i).Item("EmailTypeID")) & "'", "null") & ", " & _
                                " " & IIf(dtLogDtl.Rows(i).Item("EmailType") > 200 And dtLogDtl.Rows(i).Item("EmailType") < 300 And Trim(dtLogDtl.Rows(i).Item("EmailTypeID")) <> "", "'" & Trim(dtLogDtl.Rows(i).Item("EmailTypeID")) & "'", "null") & ", " & _
                                " " & IIf(dtLogDtl.Rows(i).Item("EmailType") > 300 And dtLogDtl.Rows(i).Item("EmailType") < 400 And Trim(dtLogDtl.Rows(i).Item("EmailTypeID")) <> "", "'" & Trim(dtLogDtl.Rows(i).Item("EmailTypeID")) & "'", "null") & ", " & _
                                " '" & Replace(dtLogDtl.Rows(i).Item("EmailAddress"), "'", "''") & "', " & _
                                " getdate() ) "
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then intSaveSuccess = -1
                        End If
                    Else 'update or remove
                        If Trim(dtLogDtl.Rows(i).Item("EmailAddress")) <> "" And Val(dtLogDtl.Rows(i).Item("RemoveFlag")) = 0 Then  ' Update
                            Qry = "Update EmailLogDtl Set " & _
                                " Email = '" & Replace(Trim(dtLogDtl.Rows(i).Item("EmailAddress")), "'", "''") & "', " & _
                                " SentDt = getdate() " & _
                                " Where pRowID = '" & dtLogDtl.Rows(i).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then intSaveSuccess = -1
                        Else                                                    ' Delete
                            Qry = "Delete EmailLogDtl " & _
                                " Where pRowID = '" & dtLogDtl.Rows(i).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then intSaveSuccess = -1
                        End If
                    End If
                End If
            Next
            '------------------------------------------------

            '--Update EmailLog-------------------------------
            Qry = "Update EmailLog set Body = '" & Replace(dtMailDtl.Rows(0).Item("Body"), "'", "''") & "', " & _
                  " SentDt = getdate() " & _
                  " Where pRowID = '" & strpRowID & "' "
            CommonFxn.ExecuteQuery(Qry)
            '------------------------------------------------

            Qry = IIf(intSaveSuccess < 0, "Error in sending the mail!<br />", "") _
                & IIf(Trim(strEmailError) = "", "", Chr(34) & Trim(strEmailError) & Chr(34) & "<br />") _
                & Format(intMailCount, "0") & " mails are being sent "
            ErrorCode2Msg(Qry)

            If intSaveSuccess >= 0 And intMailCount > 0 Then intSaveSuccess = 1
        End Sub
        Private Function GetAddressDetails() As Boolean
            Dim intCounter As Integer
            Dim arr(), arrRow() As String
            Dim drDatarow(), drNew As DataRow

            arrRow = Split(Request("hdConfigureReport_OnEmail_Save"), "|~!")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 6 Then ReDim Preserve arr(5)
                drDatarow = dtLogDtl.Select("pRowID='" & Trim(arr(0)) & "' ")

                If drDatarow.Length = 0 Then
                    drNew = dtLogDtl.NewRow()

                    drNew.Item("pRowID") = ""
                    drNew.Item("EmailAddress") = Trim(arr(1))
                    drNew.Item("EmailTypeDescr") = Trim(arr(1))
                    drNew.Item("EmailType") = Trim(arr(2))
                    drNew.Item("EmailTypeID") = Trim(arr(3))
                    drNew.Item("removeFlag") = Val(arr(4))
                    dtLogDtl.Rows.Add(drNew)
                    GetAddressDetails = True
                Else
                    If drDatarow(0).Item("EmailAddress") <> Trim(arr(1)) _
                           Or drDatarow(0).Item("RemoveFlag") <> Val(arr(4)) Then
                        drDatarow(0).Item("EmailAddress") = Trim(arr(1))
                        drDatarow(0).Item("EmailTypeDescr") = Trim(arr(1))
                        drDatarow(0).Item("RemoveFlag") = Val(arr(4))
                        GetAddressDetails = True
                    End If
                End If
            Next

        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_SendEmail() As String
            Dim l As Integer
            Dim strSomeScript As String

            strSomeScript = ""
            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "ConfigureReport_OnEmail_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Show Rows ------------------------------------------------------------------------
            For l = 0 To dtLogDtl.Rows.Count - 1
                strSomeScript &= "ConfigureReport_OnEmail_addItem(" _
                    & " '" & Trim(dtLogDtl.Rows(l).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtLogDtl.Rows(l).Item("EmailTypeID")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtLogDtl.Rows(l).Item("EmailAddress")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtLogDtl.Rows(l).Item("EmailType")) & "', " _
                    & " '" & Val(dtLogDtl.Rows(l).Item("RemoveFlag")) & "');" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ConfigureReport_OnEmail_SetIndex(ConfigureReport_OnEmail_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()

            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SendEmail,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('SENDEMAIL', SendEmail, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Load Send Email HTC-JS File --------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("SendEmailHTC_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/Scripts/ConfigureReport_OnEmail.js")
            sbScript.Append(BuildClientSideScript_SendEmail())
            '' ----------------------------------------------------------------------


            '' ---- Save Values -----------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   var oObj, iEmailCount = 0;" & vbNewLine)

            sbScript.Append("   oObj = GetObjectByID('txtBody');" & vbNewLine)
            sbScript.Append("   if(oObj != null && IsBlank(oObj.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Email Contents.'); oObj.focus(); return false;  }" & vbNewLine)

            sbScript.Append("   iEmailCount = ConfigureReport_OnEmail_Save();" & vbNewLine)

            sbScript.Append("   if(iEmailCount < 1) " & vbNewLine)
            sbScript.Append("   { alert('Please Specify Valid Email Address.'); return false;  }" & vbNewLine)

            ' Bind Editor value to textarea
            sbScript.Append("   var objFrame =  document.getElementById('frameEditor');" & vbNewLine)
            sbScript.Append("   var objPostData = objFrame.contentWindow.document.getElementById('postData');" & vbNewLine)

            sbScript.Append("   if(objFrame != null && objPostData !=null)" & vbNewLine)
            sbScript.Append("   {" & vbNewLine)
            sbScript.Append("       var oEditorValue = objPostData.innerHTML;" & vbNewLine)
            sbScript.Append("       document.Form1.txtBody.innerHTML = strTrans(strTrans(oEditorValue,'<','&lt;'),'>','&gt;');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {  " & vbNewLine)
            If intSaveSuccess > 0 Then sbScript.Append("CloseME();" & vbNewLine)
            If intOpenMode <> 1 And Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight-100, true);" & vbNewLine)
                sbScript.Append("   LoadEditorContent();")
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Send Mail -------------------------------------------------------
            sbScript.Append("function SendMail() {" & vbNewLine)
            sbScript.Append("   GetObjectByID('btnSend').click();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class

End Namespace
