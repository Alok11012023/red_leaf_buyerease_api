Namespace BuyerEaseBH

    Partial Class SendCampaignEntry
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public SendMailCampaign As MailCampaignSend
        Public Dataset As DataSet
        Public dtDtl As DataTable

        Public strOptionID, strSentCampaignID As String
        Public strAuditLog As String
        Public intMode, intDtFormat, intRefreshNAV As Integer
        Public blnCampaignSent As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(SendCampaignEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strSentCampaignID = Trim(Request("pRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Trim(Request("hdSentCampaignID")) <> "" Then strSentCampaignID = Trim(Request("hdSentCampaignID"))

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return callSubmit(0)")
            btnSend.Attributes.Add("onclick", "return callSubmit(1)")
            Me.Title = "Send Mail Campaign"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strSql As String
            Dim drow As DataRow

            ' ==== Get Campaign Details ============================================
            strSql = "Select sc.pRowID, sc.FromEmailID, sc.ReplyEmailID, sc.Subject, sc.AttachmentFile, sc.AttachmentExtn, " & _
                " ISNULL(sc.CampaignID,'') As CampaignID, ISNULL(cl.CampaignTitle,'') As CampaignName, " & _
                " ISNULL(sc.MailingListID,'') As MailingListID, ISNULL(ml.MailingListName,'') As MailingListName, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(sc.AttachmentExtn)),'') As FileIcon, " & _
                " ISNULL((Select Count(*) From CampaignMailingListDtl mld Where mld.MailingListID = ml.pRowID),0) As MailingListCount, " & _
                " ISNULL(sc.SentUserID,'') As SentUserID, ISNULL(umSent.UserName,'') as SentUserName, sc.SentDt, sc.SentMailCount, " & _
                " sc.recUser, ISNULL(um.UserName,'') as recUserName, sc.recDt, " & _
                " sc.recAddUser, ISNULL(umAdd.UserName,'') as recAddUserName, sc.recAddDt " & _
                " From CampaignSent sc " & _
                " Left Join CampaignList cl on cl.pRowID = sc.CampaignID " & _
                " Left Join CampaignMailingListHdr ml on ml.pRowID = sc.MailingListID " & _
                " Left Join UserMaster um on um.pUserID = sc.recUser " & _
                " Left Join UserMaster umSent on umSent.pUserID = sc.SentUserID " & _
                " Left Join UserMaster umAdd on umAdd.pUserID = sc.recAddUser " & _
                " Where sc.pRowID = '" & strSentCampaignID & "' "
            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)
            ' ======================================================================

            If Dataset.Tables(0).Rows.Count < 1 Then        ' Add Mode
                intMode = 1
                strSentCampaignID = ""
                drow = dtDtl.NewRow()
                drow.Item("pRowID") = strSentCampaignID
                drow.Item("FromEmailID") = ""
                drow.Item("ReplyEmailID") = ""
                drow.Item("Subject") = ""
                drow.Item("AttachmentFile") = ""
                drow.Item("AttachmentExtn") = ""
                drow.Item("FileIcon") = ""
                drow.Item("CampaignID") = ""
                drow.Item("CampaignName") = ""
                drow.Item("MailingListID") = ""
                drow.Item("MailingListName") = ""
                drow.Item("MailingListCount") = 0
                drow.Item("SentMailCount") = 0
                drow.Item("recDt") = Format(Now, "dd/MMM/yyyy")
                drow.Item("recAddDt") = Format(Now, "dd/MMM/yyyy")
                drow.Item("recUserName") = CommonFxn.User.Name
                dtDtl.Rows.Add(drow)
            Else
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtDtl.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & ""
                If dtDtl.Rows(0).Item("recAddDt") < dtDtl.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtDtl.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtDtl.Rows(0).Item("recUserName"))
                ' Mailing List Count
                If Trim(dtDtl.Rows(0).Item("MailingListID")) <> "" Then
                    dtDtl.Rows(0).Item("MailingListName") = Trim(dtDtl.Rows(0).Item("MailingListName")) _
                        & " (" & Format(dtDtl.Rows(0).Item("MailingListCount"), "0") & ")"
                End If
            End If
            ' ======================================================================

            blnCampaignSent = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")

            If intMode = 1 Then
                If Not blnCampaignSent Then Return False
            Else
                intMode = IIf(blnCampaignSent, 2, 0)
            End If
            ' ======================================================================

            inpfileup.Visible = intMode > 0
            btnUpdate.Visible = intMode > 0
            btnSend.Visible = False And intMode > 0
            btnSend.Value = IIf(IsDBNull(dtDtl.Rows(0).Item("SentDt")), "Send", "Re-send")
            Return True
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick, btnSend.ServerClick
            Dim strSql As String
            Dim blnHdrDirty As Boolean

            ' -- Get Form Values to Datatables ---------------------------
            blnHdrDirty = GetFormValuesToDataTables()
            ' ------------------------------------------------------------

            '  If Not blnHdrDirty And Trim(strSentCampaignID) <> "" Then Exit Sub

            ' == Save Header Information ==============================================================================
            ' -- Server side Validations ---------------------------------
            'strSql = " Select pRowID from CampaignSent " & _
            '   " Where pRowID <> '" & Trim(strSentCampaignID) & "' " & _
            '   "    And CampaignTitle = '" & Replace(dtDtl.Rows(0).Item("CampaignTitle"), "'", "''") & "' "
            'Dataset = CommonFxn.GetData(strSql)
            'If Dataset.Tables(0).Rows.Count > 0 Then
            '    ErrorCode2Msg("Campaign already in user! Please choose another Campaign Name.")
            '    Exit Sub
            'End If
            ' ------------------------------------------------------------

            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Header Information --------------------------------
            If blnHdrDirty Then
                If Trim(strSentCampaignID) = "" Then
                    strSentCampaignID = CommonFxn.GenerateNewID("CampaignSent")

                    'Inserting the Data
                    strSql = "Insert into CampaignSent ( pRowID, LocID, Subject, FromEmailID, ReplyEmailID, CampaignID, MailingListID, " & _
                        " recDirty, recEnable, recAddUser, recUser ) " & _
                        " Values ('" & strSentCampaignID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(dtDtl.Rows(0).Item("Subject"), "'", "''") & "', " & _
                        " '" & Replace(dtDtl.Rows(0).Item("FromEmailID"), "'", "''") & "', " & _
                        " '" & Replace(dtDtl.Rows(0).Item("ReplyEmailID"), "'", "''") & "', " & _
                        " " & IIf(Trim(dtDtl.Rows(0).Item("CampaignID")) = "", "null", "'" & Trim(dtDtl.Rows(0).Item("CampaignID")) & "'") & ", " & _
                        " " & IIf(Trim(dtDtl.Rows(0).Item("MailingListID")) = "", "null", "'" & Trim(dtDtl.Rows(0).Item("MailingListID")) & "'") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' ) "
                    If CommonFxn.ExecuteQuery(strSql, strSentCampaignID, "Insertion of Campaign", "CampaignSent") < 0 Then
                        strSentCampaignID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert Campaign record!")
                        Exit Sub
                    End If
                Else
                    strSql = " Update CampaignSent set " & _
                        " Subject = '" & Replace(dtDtl.Rows(0).Item("Subject"), "'", "''") & "', " & _
                        " FromEmailID = '" & Replace(dtDtl.Rows(0).Item("FromEmailID"), "'", "''") & "', " & _
                        " ReplyEmailID = '" & Replace(dtDtl.Rows(0).Item("ReplyEmailID"), "'", "''") & "', " & _
                        " CampaignID = " & IIf(Trim(dtDtl.Rows(0).Item("CampaignID")) = "", "null", "'" & Trim(dtDtl.Rows(0).Item("CampaignID")) & "'") & ", " & _
                        " MailingListID = " & IIf(Trim(dtDtl.Rows(0).Item("MailingListID")) = "", "null", "'" & Trim(dtDtl.Rows(0).Item("MailingListID")) & "'") & ", " & _
                        " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID='" & strSentCampaignID & "' "
                    If CommonFxn.ExecuteQuery(strSql, strSentCampaignID, "Updation of Campaign", "CampaignSent") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Campaign record!")
                        Exit Sub
                    End If
                End If
            End If

            ' -- Upload Attachment ---------------------------------------
            UploadAttachment()
            ' ------------------------------------------------------------

            ' ===========================================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")

            intRefreshNAV = IIf(Val(Request("hdSaveMode")) > 0, 7, 1)
            LoadData()
            ErrorCode2Msg("")
        End Sub
        Private Function UploadAttachment() As Boolean
            If IsNothing(inpfileup) Then Return True
            If Not inpfileup.Visible Then Return True
            If Trim(inpfileup.PostedFile.FileName) = "" Then Return True

            ' -- Parse Attachment ----------------------------------------
            Dim strFile, strFileName, strFileExtn, xtr(), strSql As String
            strFile = inpfileup.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))
            If Trim(strFileName) = "" Then Return ""
            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' ------------------------------------------------------------

            ' -- Upload Attachment ---------------------------------------
            '  strFileName = strSentCampaignID & "." & strFileExtn
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                & "CampaignAttachments\" & strFileName
            Try
                inpfileup.PostedFile.SaveAs(strFile)

            Catch ex As Exception
                ErrorCode2Msg("Could not upload the file to server")
                Return False
            End Try
            ' ------------------------------------------------------------

            ' -- Save Attachment Details ---------------------------------
            strSql = " Update CampaignSent set " & _
                " AttachmentFile = '" & Replace(strFileName, "'", "''") & "', " & _
                " AttachmentExtn = '" & Replace(strFileExtn, "'", "''") & "' " & _
                " Where pRowID='" & strSentCampaignID & "' "
            If CommonFxn.ExecuteQuery(strSql) < 0 Then
                ErrorCode2Msg("Could not update Attachment details in the Campaign record!")
                Return False
            End If
            ' ------------------------------------------------------------

            Return True
        End Function
        Private Function GetFormValuesToDataTables() As Boolean
            Dim blnAddrDirty As Boolean


            ' -- Get Header Information ----------------------------------
            blnAddrDirty = GetOneValuesToOneField("CampaignName", Trim(Request("hdCampaignName")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("CampaignID", Trim(Request("hdCampaignID")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("MailingListName", Trim(Request("hdMailingListName")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("MailingListID", Trim(Request("hdMailingListID")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Subject", Trim(Request("txtSubject")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("FromEmailID", Trim(Request("txtFromEmailID")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("ReplyEmailID", Trim(Request("txtReplyEmailID")), blnAddrDirty)

            GetFormValuesToDataTables = blnAddrDirty
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtDtl.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtDtl.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtDtl.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtDtl.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtDtl.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtDtl.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtDtl.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If Trim(dtDtl.Rows(0).Item(strFieldName)) <> Trim(strObjectValue) Then
                    dtDtl.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Send Mails "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function StartMailCampaign(ByVal strSendCampaignID As String, Optional ByVal intStartMailCampaignFrom As Integer = 0) As String
            Dim blnSuccess As Boolean

            ' -- Make Send Mail Object ----------------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            SendMailCampaign = New MailCampaignSend(CommonFxn)
            ' -----------------------------------------------------------

            ' -- Initialize Mail Object ---------------------------------
            blnSuccess = False
            Try
                blnSuccess = SendMailCampaign.StartCampaign(strSendCampaignID, intStartMailCampaignFrom)
            Catch ex As Exception
                StartMailCampaign = "1|" & "Could Not initialize Mail Object!"
                Exit Function
            End Try
            HttpContext.Current.Session("SendMailCampaign") = SendMailCampaign
            ' -----------------------------------------------------------

            ' -- Build Message -------- ---------------------------------
            If blnSuccess Then
                StartMailCampaign = "0|" & Format(SendMailCampaign.TotalContacts, "##,##0")
            Else
                StartMailCampaign = "1|" & Trim(SendMailCampaign.ErrorMessage)
            End If
            ' -----------------------------------------------------------
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function FetchNextRecipient() As String
            Dim strRecipient As String

            SendMailCampaign = HttpContext.Current.Session("SendMailCampaign")

            If SendMailCampaign.ContactLoop < SendMailCampaign.TotalContacts Then
                strRecipient = SendMailCampaign.FetchRecipient
                If Trim(strRecipient) <> "" Then
                    FetchNextRecipient = "0|" & Format(SendMailCampaign.ContactLoop + 1, "##,##0") _
                        & "|" & Format(SendMailCampaign.TotalContacts, "##,##0") _
                        & "|" & strRecipient
                Else
                    FetchNextRecipient = "1|" & Trim(SendMailCampaign.ErrorMessage)
                End If
            Else
                FetchNextRecipient = "9|" & Format(SendMailCampaign.SuccessCount, "##,##0") _
                    & "|" & Format(SendMailCampaign.TotalContacts, "##,##0")
            End If
            HttpContext.Current.Session("SendMailCampaign") = SendMailCampaign
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function SendNextMail() As String
            Dim blnSuccess As Boolean

            SendMailCampaign = HttpContext.Current.Session("SendMailCampaign")
            If SendMailCampaign.ContactLoop < SendMailCampaign.TotalContacts Then
                blnSuccess = SendMailCampaign.SendMail()
                If blnSuccess Then
                    SendNextMail = "0|" & "mail sent"
                Else
                    SendNextMail = "1|" & Trim(SendMailCampaign.ErrorMessage)
                End If
            Else
                SendNextMail = "9|"
            End If
            HttpContext.Current.Session("SendMailCampaign") = SendMailCampaign
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function StopMailCampaign() As String
            SendMailCampaign = HttpContext.Current.Session("SendMailCampaign")
            SendMailCampaign.StopCampaign()
            HttpContext.Current.Session("SendMailCampaign") = Nothing
            Return "9|"
        End Function
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SendCampaignEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SENDCAMPAIGNENTRY', SendCampaignEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
