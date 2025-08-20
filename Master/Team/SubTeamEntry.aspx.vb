Namespace BuyerEaseBH

    Partial Class SubTeamEntry
        Inherits System.Web.UI.Page


#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public ds As DataSet
        Public dtSubTeamDtl, dtTeamDtl, dtCompanyList, dtSubTeamHdr, dtFormConfig As DataTable
        Public dr() As DataRow

        Public strOptionID, strpRowID, strTeamType, strTeamTypeDescr, strQry, strAuditLog As String
        Public intDtFormat, intMode, intSaveSuccess As Int16
        Dim blnHeaderDirty, blnShowTnAAlertTempChk As Boolean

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
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(SubTeamEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strTeamType = Format(Val(Request("TeamType")), "00")

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(Request("hdpRowID")) <> "" Then strpRowID = Trim(Request("hdpRowID"))

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return SaveData()")
            Me.Title = Trim(strTeamTypeDescr) & " - Team Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("SUBTEAMENTRY")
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
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim Drow As DataRow
            Dim iLoop As Integer

            If Trim(strTeamType) = "" Then
                strTeamType = FrontObject.RetrieveInfo("SubTeamHdr", "pRowID = '" & strpRowID & "'", "UserType")
            End If
            ' -- Load Team Type -----------------------------------------------------------
            strQry = " Select sys.SubID, ISNULL(ur.SubDescr,sys.SubDescr) As SubDescr " & _
                " From Sysdata22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Where sys.GenID = '35' And sys.MainID = '00' And sys.SubID = '" & strTeamType & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Return False
            strTeamTypeDescr = ds.Tables(0).Rows(0).Item("SubDescr")
            ' -----------------------------------------------------------------------------

            ' == Load Sub Team Details ========================================================================================
            ' -- Load Sub Team Header -----------------------------------------------------
            strQry = "Select ISNULL(sth.HeadUserID,'') as HeadUserID, ISNULL(Umst.UserName,'') as HeadUserName, " & _
                "   DateAdd(ss," & CommonFxn.User.TimeDiff & ",sth.recDt) recDt, " & _
                "   DateAdd(ss," & CommonFxn.User.TimeDiff & ",sth.recAddDt) recAddDt, ISNULL(um.UserName,'') As recUserName, " & _
                "   sth.AutoApprove, sth.AutoApprovePO " & _
                " from SubTeamHdr sth " & _
                " Left Join UserMaster Umst on Umst.pUserID = sth.HeadUserID " & _
                " Left outer join UserMaster um On um.pUserID = sth.recUser " & _
                " Where pRowID = '" & strpRowID & "'"
            ' -----------------------------------------------------------------------------

            ' -- Load Members' Details ----------------------------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " SELECT ISNULL(Dtl.pRowID,'') as pRowID, 1 as IsSelected, " & _
                "   IsHead = (Case When ISNULL(Dtl.UserID,'') = ISNULL(Hdr.HeadUserID,'') Then 1 Else 0 End), " & _
                "   ISNULL(Dtl.UserID,'') As UserID, ISNULL(UMst.UserName,'') As SubTeamUserName,  " & _
                " ISNULL(UMst.LoginName,'') As LoginName, ISNULL(UMst.recEnable, 0) As UserEnable, ISNULL(Dtl.HasTnAAlertTempRight,1) As HasTnAAlertTempRight " & _
                " FROM SubTeamDtl Dtl " & _
                " INNER JOIN SubTeamHdr Hdr on Hdr.pRowID = Dtl.SubTeamHdrID " & _
                " INNER JOIN UserMaster UMst on UMst.pUserID = Dtl.UserID " & _
                " WHERE Dtl.SubTeamHdrID = '" & strpRowID & "' " & _
                " ORDER BY IsHead desc "
            ' -----------------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtSubTeamHdr = ds.Tables(0)
            dtSubTeamDtl = ds.Tables(1)
            ' =================================================================================================================

            ' == Initalize Variables ==========================================================================================
            If ds.Tables(0).Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                Drow = dtSubTeamHdr.NewRow()
                Drow.Item("HeadUserID") = ""
                Drow.Item("HeadUserName") = ""
                Drow.Item("AutoApprove") = 1
                Drow.Item("AutoApprovePO") = 1
                dtSubTeamHdr.Rows.Add(Drow)
            Else
                intMode = 0

                ' Audit Trail
                strAuditLog = "Created on " & Format(ds.Tables(0).Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If ds.Tables(0).Rows(0).Item("recAddDt") < ds.Tables(0).Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(ds.Tables(0).Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(ds.Tables(0).Rows(0).Item("recUserName"))
            End If
            ' -----------------------------------------------------------------------------

            ' -- Set Mode -----------------------------------------------------------------
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If

            btnUpdate.Visible = intMode > 0

            ' Added by Mohit on 29 Jul 2015 for [TnA Alert List] access rights (Indian Inc)
            blnShowTnAAlertTempChk = CommonFxn.GetOption("301024000")
            ' =================================================================================================================

            ' == Load More Details ============================================================================================
            ' -- Load Divisions -----------------------------------------------------------
            For iLoop = 0 To dtSubTeamDtl.Rows.Count - 1
                dtSubTeamDtl.Rows(iLoop).Item("LoginName") = Trim(CommonFxn.DecrypStr("", dtSubTeamDtl.Rows(iLoop).Item("LoginName"), 50))
            Next
            ' -----------------------------------------------------------------------------

            ' -- Load Divisions -----------------------------------------------------------
            LoadTeams()
            ' -----------------------------------------------------------------------------

            ' -- Load Company Details -----------------------------------------------------
            LoadCompany()
            ' -----------------------------------------------------------------------------

            ' =================================================================================================================

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayData()
            Dim bVal As Boolean

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' == Display Header ===============================================================================================
            ' -- Sub Team Name ------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Name&nbsp;</td>")
            Response.Write("<td nowrap width='98%' colspan='4' align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtHeadUserName' name='txtHeadUserName' type='text' value='" & Trim(dtSubTeamHdr.Rows(0).Item("HeadUserName")) & "' readonly class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='1' />")
            Response.Write("<input type='hidden' id='hdHeadUserID' name='hdHeadUserID' value='" & Trim(dtSubTeamHdr.Rows(0).Item("HeadUserID")) & "'>")
            Response.Write("<input type='hidden' id='hdpRowID' name='hdpRowID' value='" & Trim(strpRowID) & "'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Auto Approve Invoices ----------------------------------------------------
            bVal = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041") And strTeamType = "01"
            If bVal Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Invoice&nbsp;</td>")
                Response.Write("<td nowrap width='98%' colspan='4' align='left' valign='middle'  class='BorderRight BorderBottom questext2'>")
                Response.Write("<input type='checkbox' id='chkAutoApprove' name='chkAutoApprove' " & IIf(intMode > 0, "", "disabled") & " " & IIf(Val(dtSubTeamHdr.Rows(0).Item("AutoApprove")) > 0, " checked ", "") & " value='1' />")
                If intMode > 0 Then Response.Write("<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkAutoApprove" & Chr(34) & ")'>")
                Response.Write("&nbsp;Automatically Approve Invoices&nbsp;</a>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------------------------

            ' -- Auto Approve PO ----------------------------------------------------------
            bVal = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "042") And strTeamType = "01" _
                And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~06")) > 0
            If bVal Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Invoice&nbsp;</td>")
                Response.Write("<td nowrap width='98%' colspan='4' align='left' valign='middle'  class='BorderRight BorderBottom questext2'>")
                Response.Write("<input type='checkbox' id='chkAutoApprovePO' name='chkAutoApprovePO' " & IIf(intMode > 0, "", "disabled") & " " & IIf(Val(dtSubTeamHdr.Rows(0).Item("AutoApprovePO")) > 0, " checked ", "") & " value='1' />")
                If intMode > 0 Then Response.Write("<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkAutoApprovePO" & Chr(34) & ")'>")
                Response.Write("&nbsp;Automatially Approve Purchase Orders&nbsp;</a>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------------------------

            ' -- Gap ----------------------------------------------------------------------
            Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>")
            ' =================================================================================================================
            Response.Write("</table>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' == Display Sub Team Details =====================================================================================
            ' -- Team Members -------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='6' valign='top'>")
            DisplayMembers()
            Response.Write("</td></tr>")
            ' -----------------------------------------------------------------------------

            ' -- Teams / Divisions --------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='6' valign='top'>")
            DisplayTeams()
            Response.Write("</td></tr>")
            ' -----------------------------------------------------------------------------

            ' -- Compamies ----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='6' valign='top'>")
            DisplayCompany()
            Response.Write("</td></tr>")
            ' -----------------------------------------------------------------------------

            ' -- Footer -------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='90%' colspan='4' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' colspan='2' align='right' class='BorderPageBottom silver' height='20'>&nbsp;")
            Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                    & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                    & " href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a>")
            Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
            Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim blnMembers, blnTeams, blnCompany As Boolean

            ' -- Get Form Values ----------------------------------------
            'blnHeaderDirty = FrontObject.SetValueToDataRow(dtSubTeamHdr.Rows(0), "HeadUserID", Trim(Request("hdHeadUserID")), blnHeaderDirty)
            'blnHeaderDirty = FrontObject.SetValueToDataRow(dtSubTeamHdr.Rows(0), "HeadUserName", Trim(Request("txtHeadUserName")), blnHeaderDirty)
            blnHeaderDirty = FrontObject.SetValueToDataRow(dtSubTeamHdr.Rows(0), "AutoApprove", Val(Request("chkAutoApprove")), blnHeaderDirty)
            blnHeaderDirty = FrontObject.SetValueToDataRow(dtSubTeamHdr.Rows(0), "AutoApprovePO", Val(Request("chkAutoApprovePO")), blnHeaderDirty)

            blnMembers = GetMemberList()
            blnTeams = GetTeamList()
            blnCompany = GetCompanyList()
            ' ------------------------------------------------------------

            ' -- Server side Validation ---------------------------------
            strQry = "Select HeadUserID From SubTeamHdr  " & _
                " Where UserType = '" & strTeamType & "' And HeadUserID = '" & Trim(dtSubTeamHdr.Rows(0).Item("HeadUserID")) & "' And pRowID <> '" & strpRowID & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg(Trim(dtSubTeamHdr.Rows(0).Item("HeadUserName")) & " is already heading a team!")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' == Save Header Information =================================
            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            

            If blnMembers Or blnHeaderDirty Then
                If Trim(strpRowID) = "" Then
                    strpRowID = CommonFxn.GenerateNewID("SubTeamHdr")
                    strQry = "Insert into SubTeamHdr ( pRowID, LocID, UserType, HeadUserID, " & _
                        " AutoApprove, AutoApprovePO, recDirty, recEnable, recUser ) " & _
                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strTeamType & "', '" & Trim(dtSubTeamHdr.Rows(0).Item("HeadUserID")) & "', " & _
                        " " & Val(dtSubTeamHdr.Rows(0).Item("AutoApprove")) & ", " & _
                        " " & Val(dtSubTeamHdr.Rows(0).Item("AutoApprovePO")) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert the header record!")
                        Exit Sub
                    End If
                Else
                    strQry = " Update SubTeamHdr set HeadUserID = '" & Trim(dtSubTeamHdr.Rows(0).Item("HeadUserID")) & "', " & _
                        " AutoApprove = " & Val(dtSubTeamHdr.Rows(0).Item("AutoApprove")) & ", " & _
                        " AutoApprovePO = " & Val(dtSubTeamHdr.Rows(0).Item("AutoApprovePO")) & ", " & _
                        " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update the header record!")
                        Exit Sub
                    End If
                End If
            End If

            If blnMembers Then
                If Not SaveMemberList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not set Team Member Record!")
                    Exit Sub
                End If
            End If

            If blnTeams Then
                If Not SaveTeamList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not set Team Association!")
                    Exit Sub
                End If
            End If

            If blnCompany Then
                If Not SaveCompanyList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not set Company Association!")
                    Exit Sub
                End If
            End If
            '' ===========================================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Memebers "
        Public Sub DisplayMembers()
            Dim intExShowNoShow As FrontCommon.FormContentShow
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Members")

            Response.Write("<table name='exHdrMembers' id='exHdrMembers' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            '============== Heading Row ============================================================
            ' -- Plus / Minus Icon --------------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Members" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgMembers' id='exImgMembers' />")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------------

            ' -- Member Caption -----------------------------------------------------------
            Response.Write("<td nowrap colspan='2' width='96%' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Members' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Members" & Chr(34) & ", true)'>Members")
            If dtSubTeamDtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtSubTeamDtl.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")

            Response.Write("<input type='button' name='btnSubTeamMember_AddRow' id='btnSubTeamMember_AddRow' onclick='SubTeamMember_MemberSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdSubTeamMember_AddRowDs' id='hdSubTeamMember_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdSubTeamMember_AddRowID' id='hdSubTeamMember_AddRowID' />")
            Response.Write("<input type='hidden' id='hdSubTeamMember_Save' name='hdSubTeamMember_Save' />")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------------

            ' -- Make A/c Head ------------------------------------------------------------
            Response.Write("<td nowrap id='exMembers' name='exMembers' width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then
                Response.Write("<input id='btnSubTeamMember_MakeHead' type='button' value='A/C Head' onclick='javascript:SubTeamMember_MakeHead()' name='btnSubTeamMember_MakeHead' class='InputButton AncHomePage' style='width: 72px; height: 20px' />")
            End If
            Response.Write("&nbsp;</td>")
            ' -----------------------------------------------------------------------------

            ' -- Add Member ---------------------------------------------------------------
            Response.Write("<td nowrap id='exMembers' name='exMembers' width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then
                Response.Write("<input id='btnSubTeamMember_UserHelp' class='InputButton AncHomePage' type='button' value='Add Members' onclick='javascript:SubTeamMember_SelectMember()' name='btnSubTeamMember_UserHelp' style='width: 100px; height: 20px' />")
            End If
            Response.Write("&nbsp;</td>")
            ' -----------------------------------------------------------------------------

            ' -- Open User Master ---------------------------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("<div id='exMembers' name='exMembers' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<input id='btnSubTeamMember_OpenUserNAV' type='button' value='User(s)' onclick='javascript:jsCallMasterForm(" & Chr(34) & "USERNAV" & Chr(34) & ")' name='btnSubTeamMember_OpenUserNAV' class='InputButton AncHomePage' style='width: 72px; height: 20px' />")
            Response.Write("</div>")
            Response.Write("<div id='exMembersNot' name='exMembersNot' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "none", "") & "'>&nbsp;</div>")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------------
            Response.Write("</tr>")
            '=======================================================================================

            '============== Member List ============================================================
            Response.Write("<tr id='exMembers' name='exMembers' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='SubTeamMember_Table' name='SubTeamMember_Table' width='100%' cellpadding='0' cellspacing='0' border='0' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '=======================================================================================
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Protected Function BuildClientSideScript_SubTeamMemberList() As String

            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "SubTeamMember_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " & dtTeamDtl.Rows.Count & ", " & dtCompanyList.Rows.Count & "," & IIf(blnShowTnAAlertTempChk, 1, 0) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtSubTeamDtl.Rows.Count - 1
                strSomeScript &= "SubTeamMember_addItem(" _
                    & " '" & Replace(Trim(dtSubTeamDtl.Rows(iLoop).Item("SubTeamUserName")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtSubTeamDtl.Rows(iLoop).Item("LoginName")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtSubTeamDtl.Rows(iLoop).Item("UserID")) & "', " _
                    & " '" & Trim(dtSubTeamDtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " " & Val(dtSubTeamDtl.Rows(iLoop).Item("UserEnable")) & ", " _
                    & " " & Val(dtSubTeamDtl.Rows(iLoop).Item("IsSelected")) & "," _
                    & " " & Val(dtSubTeamDtl.Rows(iLoop).Item("HasTnAAlertTempRight")) _
                    & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "SubTeamMember_SetIndex(SubTeamMember_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Private Function SaveMemberList() As Boolean
            Dim iLoop As Integer
            Dim strNewID As String


            For iLoop = 0 To dtSubTeamDtl.Rows.Count - 1
                strQry = " Select sd.pRowID From SubTeamDtl sd, SubTeamHdr sh " & _
                    " Where sh.pRowID = sd.SubTeamHdrID And sh.UserType = '" & strTeamType & "' " & _
                    "       And sd.SubTeamHdrID = '" & strpRowID & "' " & _
                    "       And sd.UserID = '" & Trim(dtSubTeamDtl.Rows(iLoop).Item("UserID")) & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count < 1 And Val(dtSubTeamDtl.Rows(iLoop).Item("IsSelected")) > 0 Then
                    strNewID = CommonFxn.GenerateNewID("SubTeamDtl")
                    strQry = "Insert into SubTeamDtl ( pRowID, LocID, " & _
                        " SubTeamHdrID, UserID, IsHead, recEnable, recDirty, recUser, HasTnAAlertTempRight) " & _
                        " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', " & _
                        " '" & Trim(dtSubTeamDtl.Rows(iLoop).Item("UserID")) & "', " & _
                        " '" & Val(dtSubTeamDtl.Rows(iLoop).Item("IsHead")) & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "', " & Val(dtSubTeamDtl.Rows(iLoop).Item("HasTnAAlertTempRight")) & " )"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                ElseIf ds.Tables(0).Rows.Count > 0 AndAlso Val(dtSubTeamDtl.Rows(iLoop).Item("IsSelected")) > 0 AndAlso blnShowTnAAlertTempChk Then
                    strQry = "Update SubTeamDtl Set " & _
                        " HasTnAAlertTempRight = " & Val(dtSubTeamDtl.Rows(iLoop).Item("HasTnAAlertTempRight")) & "," & _
                        " recDt = getDate(), recUser = '" & CommonFxn.User.ID & "'" & _
                        " Where pRowID = '" & ds.Tables(0).Rows(0).Item("pRowID") & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                ElseIf ds.Tables(0).Rows.Count > 0 And Val(dtSubTeamDtl.Rows(iLoop).Item("IsSelected")) < 1 Then
                    strQry = "Delete SubTeamDtl Where pRowID = '" & ds.Tables(0).Rows(0).Item("pRowID") & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next

            Return True
        End Function
        Private Function GetMemberList() As Boolean
            Dim intCounter, intIsHead As Integer
            Dim arr(), arrRow() As String
            Dim drUserDetail(), drUserNew As DataRow
            Dim blnHead, blnDirty As Boolean

            arrRow = Split(Trim(Request("hdSubTeamMember_Save")), "|~!")
            If IsNothing(arrRow) Then Return False

            blnHead = False : blnDirty = False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 6 Then ReDim Preserve arr(5)
                If Trim(arr(1)) = "" Then Continue For
                
                intIsHead = 0

                drUserDetail = dtSubTeamDtl.Select("UserID = '" & Trim(arr(1)) & "'")
                If Not blnHead And Val(arr(4)) > 0 Then
                    intIsHead = 1 : blnHead = True
                    blnHeaderDirty = FrontObject.SetValueToDataRow(dtSubTeamHdr.Rows(0), "HeadUserID", Trim(arr(1)), blnHeaderDirty)
                    blnHeaderDirty = FrontObject.SetValueToDataRow(dtSubTeamHdr.Rows(0), "HeadUserName", Trim(arr(2)), blnHeaderDirty)
                End If

                If drUserDetail.Length < 1 Then
                    drUserNew = dtSubTeamDtl.NewRow()
                    drUserNew.Item("pRowID") = ""
                    drUserNew.Item("UserID") = Trim(arr(1))
                    drUserNew.Item("SubTeamUserName") = Trim(arr(2))
                    drUserNew.Item("LoginName") = Trim(arr(3))
                    drUserNew.Item("IsHead") = intIsHead
                    drUserNew.Item("IsSelected") = Val(arr(4))
                    drUserNew.Item("UserEnable") = 1
                    drUserNew.Item("HasTnAAlertTempRight") = Val(arr(5))
                    dtSubTeamDtl.Rows.Add(drUserNew)
                    blnDirty = True
                Else

                    If drUserDetail(0).Item("IsHead") <> intIsHead _
                            Or drUserDetail(0).Item("IsSelected") <> Val(arr(4)) _
                            Or drUserDetail(0).Item("HasTnAAlertTempRight") <> Val(arr(5)) Then
                        drUserDetail(0).Item("IsHead") = intIsHead
                        drUserDetail(0).Item("IsSelected") = Val(arr(4))
                        drUserDetail(0).Item("HasTnAAlertTempRight") = Val(arr(5))
                        blnDirty = True
                    End If
                End If
            Next
            Return blnDirty
        End Function
#End Region

#Region " Teams / Divisions "
        Public Sub LoadTeams()

            ' -- Load Team Details -------------------------
            strQry = " Select th.pRowID As TeamID, th.TeamDescr, CoUM.UserName As CoUserName, 0 As IsDirty, " & _
                " ISNULL((Select Count(*) From TeamDtl td " & _
                " 	Where td.TeamHdrID = th.pRowID And td.SubTeamID = '" & strpRowID & "'),0) as IsSelected " & _
                " From TeamHdr th " & _
                " Inner Join UserMaster CoUM on CoUM.pUserID = th.CoUserID " & _
                " Order by IsSelected Desc, th.TeamDescr "
            ' ----------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtTeamDtl = ds.Tables(0)

        End Sub
        Public Sub DisplayTeams()
            ' If InStr("__01__02__03__04__", strTeamType) < 1 Then Exit Sub

            Dim intExShowNoShow As FrontCommon.FormContentShow
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Teams")
            '================= Teams Table =======================================================
            Response.Write("<table name='exHdrTeams' id='exHdrTeams' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Teams" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgTeams' id='exImgTeams' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Teams' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Teams" & Chr(34) & ")'>")
            Response.Write("Divisions (Teams or Business Units)")
            If dtTeamDtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtTeamDtl.Select("IsSelected>0").Length, "##,##0") & " of " & Format(dtTeamDtl.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdSubTeamDivision_Save' name='hdSubTeamDivision_Save' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Teams" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exTeams' name='exTeams' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            DisplayTeamList()
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End Teams Table =======================================================
        End Sub
        Private Sub DisplayTeamList()
            Dim iLoop As Integer
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            For iLoop = 0 To dtTeamDtl.Rows.Count - 1
                If Val(dtTeamDtl.Rows(iLoop).Item("IsSelected")) < 1 And intMode < 1 Then Continue For

                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop questext2'>&nbsp;" & (iLoop + 1) & ".</td>")

                ' Checkbox 
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderTop questext2'>&nbsp;")
                Response.Write("<input type='checkbox' id='chkDivisionInclude_" & iLoop & "' name='chkDivisionInclude_" & iLoop & "' " _
                    & " " & IIf(Val(dtTeamDtl.Rows(iLoop).Item("IsSelected")) > 0, " checked ", "") & " " _
                    & " " & IIf(intMode > 0, "", " disabled ") & " value='" & Trim(dtTeamDtl.Rows(iLoop).Item("TeamID")) & "' />")
                Response.Write("&nbsp;</td>")

                ' Team Name 
                Response.Write("<td nowrap width='48%' align='left' valign='middle' class='BorderTop questext2'>")
                If intMode > 0 Then Response.Write("<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkDivisionInclude_" & iLoop & "" & Chr(34) & ")'>")
                Response.Write("" & Trim(dtTeamDtl.Rows(iLoop).Item("TeamDescr")) & "</a>&nbsp;</td>")

                ' Coordinator
                Response.Write("<td nowrap width='50%' align='left' valign='middle' class='BorderTop questext2'>")
                Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "TEAME" & Chr(34) & "," & Chr(34) & Trim(dtTeamDtl.Rows(iLoop).Item("TeamID")) & Chr(34) & ")'>")
                Response.Write("" & Trim(dtTeamDtl.Rows(iLoop).Item("CoUserName")) & "</a>&nbsp;</td>")

                Response.Write("</tr>")

            Next

            Response.Write("</table>")

        End Sub
        Private Function SaveTeamList() As Boolean
            Dim iLoop As Integer
            Dim strNewID As String

            For iLoop = 0 To dtTeamDtl.Rows.Count - 1
                If Val(dtTeamDtl.Rows(iLoop).Item("IsDirty")) < 1 Then Continue For

                If dtTeamDtl.Rows(iLoop).Item("IsSelected") = 1 Then        ' Insert
                    strNewID = CommonFxn.GenerateNewID("TeamDtl")
                    strQry = "Insert into TeamDtl ( pRowID, LocID, " & _
                        " TeamHdrID, SubTeamID, UserID, UserType, recDirty, recEnable, recUser) " & _
                        " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(dtTeamDtl.Rows(iLoop).Item("TeamID")) & "', " & _
                        " '" & strpRowID & "', '" & Trim(dtSubTeamHdr.Rows(0).Item("HeadUserID")) & "', '" & strTeamType & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                Else                                                    ' Delete
                    strQry = " Delete TeamDtl " & _
                        " Where TeamHdrID = '" & Trim(dtTeamDtl.Rows(iLoop).Item("TeamID")) & "' " & _
                        "   And SubTeamID = '" & strpRowID & "' "
                End If
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next

            Return True
        End Function
        Private Function GetTeamList() As Boolean
            Dim intCounter As Integer
            Dim arr(), arrRow() As String
            Dim drTeamDtl() As DataRow
            Dim blnDirty As Boolean = False

            arrRow = Split(Trim(Request("hdSubTeamDivision_Save")), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 2 Then ReDim Preserve arr(1)
                If Trim(arr(1)) = "" Then Continue For

                drTeamDtl = dtTeamDtl.Select("TeamID = '" & Trim(arr(0)) & "'")
                If drTeamDtl.Length < 1 Then Continue For

                If Val(drTeamDtl(0).Item("IsSelected")) = Val(arr(1)) Then Continue For

                drTeamDtl(0).Item("IsSelected") = Val(arr(1))
                drTeamDtl(0).Item("IsDirty") = 1
                blnDirty = True
            Next
            Return blnDirty
        End Function
#End Region

#Region " Company "
        Public Sub LoadCompany()

            ' -- Load Company Details -------------------------
            strQry = " Select co.pRowID As CompanyID, co.DisplayName As CompanyName, 0 As IsDirty, " & _
                "       IsSelected = (CASE WHEN ISNULL(sc.CompanyID,'') <> '' THEN 1 ELSE 0 END) " & _
                " From AssoHeader co " & _
                " Left Join SubTeamCompanyDtl sc on sc.CompanyID = co.pRowID And sc.SubTeamHdrID = '" & strpRowID & "' " & _
                " Where co.AssociateTypeID = '91' " & _
                " Order by IsSelected Desc, CompanyName "
            ' ----------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtCompanyList = ds.Tables(0)

        End Sub
        Public Sub DisplayCompany()
            If IsNothing(dtCompanyList) Then Exit Sub
            If dtCompanyList.Rows.Count < 2 Then Exit Sub

            Dim intExShowNoShow As FrontCommon.FormContentShow
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Company")
            '================= Company Table =======================================================
            Response.Write("<table name='exHdrCompany' id='exHdrCompany' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Company" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgCompany' id='exImgCompany' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Company' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Company" & Chr(34) & ")'>")
            Response.Write("Company (or Division)")
            If dtCompanyList.Rows.Count > 0 Then Response.Write(" [" & Format(dtCompanyList.Select("IsSelected > 0").Length, "##,##0") & " of " & Format(dtCompanyList.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdSubTeamCompany_Save' name='hdSubTeamCompany_Save' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Company" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exCompany' name='exCompany' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            DisplayCompanyList()
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End Company Table =======================================================
        End Sub
        Private Sub DisplayCompanyList()
            Dim iLoop As Integer
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            For iLoop = 0 To dtCompanyList.Rows.Count - 1
                If Val(dtCompanyList.Rows(iLoop).Item("IsSelected")) < 1 And intMode < 1 Then Continue For

                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop questext2'>&nbsp;" & (iLoop + 1) & ".</td>")

                ' Checkbox 
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderTop questext2'>&nbsp;")
                Response.Write("<input type='checkbox' id='chkCompanyInclude_" & iLoop & "' name='chkCompanyInclude_" & iLoop & "' " _
                    & " " & IIf(Val(dtCompanyList.Rows(iLoop).Item("IsSelected")) > 0, " checked ", "") & " " _
                    & " " & IIf(intMode > 0, "", " disabled ") & " value='" & Trim(dtCompanyList.Rows(iLoop).Item("CompanyID")) & "' />")
                Response.Write("&nbsp;</td>")

                ' Company Name 
                Response.Write("<td nowrap width='98%' align='left' valign='middle' class='BorderTop questext2'>")
                If intMode > 0 Then Response.Write("<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkCompanyInclude_" & iLoop & "" & Chr(34) & ")'>")
                Response.Write("" & Trim(dtCompanyList.Rows(iLoop).Item("CompanyName")) & "</a>&nbsp;</td>")

                Response.Write("</tr>")
            Next

            Response.Write("</table>")

        End Sub
        Private Function SaveCompanyList() As Boolean
            Dim iLoop As Integer
            Dim strNewID As String

            For iLoop = 0 To dtCompanyList.Rows.Count - 1
                If Val(dtCompanyList.Rows(iLoop).Item("IsDirty")) < 1 Then Continue For

                If dtCompanyList.Rows(iLoop).Item("IsSelected") = 1 Then        ' Insert
                    strNewID = CommonFxn.GenerateNewID("SubTeamCompanyDtl")
                    strQry = "Insert into SubTeamCompanyDtl ( pRowID, LocID, " & _
                        " SubTeamHdrID, CompanyID, recDirty, recEnable, recUser) " & _
                        " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', '" & Trim(dtCompanyList.Rows(iLoop).Item("CompanyID")) & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                Else                                                    ' Delete
                    strQry = " Delete SubTeamCompanyDtl " & _
                        " Where CompanyID = '" & Trim(dtCompanyList.Rows(iLoop).Item("CompanyID")) & "' " & _
                        "   And SubTeamHdrID = '" & strpRowID & "' "
                End If
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next

            Return True
        End Function
        Private Function GetCompanyList() As Boolean
            Dim intCounter As Integer
            Dim arr(), arrRow() As String
            Dim drCompanyDtl() As DataRow
            Dim blnDirty As Boolean = False

            arrRow = Split(Trim(Request("hdSubTeamCompany_Save")), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 2 Then ReDim Preserve arr(1)

                If Trim(arr(1)) = "" Then Continue For

                drCompanyDtl = dtCompanyList.Select("CompanyID = '" & Trim(arr(0)) & "'")
                If drCompanyDtl.Length < 1 Then Continue For

                If Val(drCompanyDtl(0).Item("IsSelected")) = Val(arr(1)) Then Continue For

                drCompanyDtl(0).Item("IsSelected") = Val(arr(1))
                drCompanyDtl(0).Item("IsDirty") = 1
                blnDirty = True
            Next
            Return blnDirty
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SubTeamEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('SUBTEAMENTRY', SubTeamEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- Sub Team Member List --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("SubTeamEntry_JS", "SubTeamEntry.js")
            sbScript.Append(BuildClientSideScript_SubTeamMemberList())
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function SaveData() {" & vbNewLine)
            sbScript.Append("   if(!SubTeamMember_Save()) return false;" & vbNewLine)
            sbScript.Append("   if(!SubTeamDivision_Save()) return false;" & vbNewLine)
            sbScript.Append("   if(!SubTeamCompany_Save()) return false;" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("   SetParentAttributeByID('Buttgo', '', 'click', '');" & vbNewLine)
                '' sbScript.Append("   CloseME();" & vbNewLine)
            End If

            sbScript.Append("   SetAttributeByID('txtTeamDescr', '', 'focus', '');" & vbNewLine)

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(780, screen.availHeight - 40, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
