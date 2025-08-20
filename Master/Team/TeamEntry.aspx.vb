Namespace BuyerEaseBH

    Partial Class TeamEntry
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds, dsTemp, dsContact As DataSet
        Public dtHdr, dtTeamType, dtDtl, dtAssoCount, dtFormConfig As DataTable
        Public dr() As DataRow

        Public strOptionID, strParam, strpRowID, strValue As String
        Public strRemoveStatus, str2view, strAuditLog, strFilePath, strTeamType As String
        Public intDtFormat, intMode, intAction, intSaveSuccess, intErrorCode, intDelete, IsTabView As Int16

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
            Ajax.Utility.RegisterTypeForAjax(GetType(TeamEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strParam = FrontObject.FixURL(Trim(Request("Param")))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("Mode"))
            strTeamType = Trim(Request("TeamType"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(Request("hdpRowID")) <> "" Then strpRowID = Trim(Request("hdpRowID"))

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)

            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return SaveData()")
            Me.Title = "Division (Team or Business Unit) Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("TEAMENTRY")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("TEAMENTRY ")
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
#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drow As DataRow

            ' -- Load Team Header --------------------------
            strQry = " Select ISNULL(TH.pRowID,'') as pRowID, " & _
                " ISNULL(TH.TeamDescr,'') as TeamDescr, ISNULL(TH.CoUserID,'') as CoUserID, " & _
                " ISNULL(UMst.UserName,'') as CoUserName, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",TH.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",TH.recAddDt) recAddDt, ISNULL(um.UserName,'') As recUserName " & _
                " from TeamHdr TH " & _
                " Left Join UserMaster UMst on UMst.pUserID =  TH.CoUserID " & _
                " Left outer join UserMaster um On um.pUserID = TH.recUser " & _
                " Where pRowID = '" & strpRowID & "'"

            ' --Load Team Dtl-------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select ISNULL(Dtl.pRowID,'') as pRowID, 1 as IsSelected, 0 As recDirty, " & _
                "       ISNULL(Dtl.UserType,'') as UserType, ISNULL(Dtl.SubTeamID,'') as SubTeamID, " & _
                "   ISNULL(sHdr.HeadUserID,'') as UserID, ISNULL(sHdr.UserName,'') as UserName " & _
                " From TeamDtl Dtl " & _
                " Left join SubTeamHeader sHdr on sHdr.pRowID = Dtl.SubTeamID " & _
                " Where TeamHdrID = '" & strpRowID & "' " & _
                " Order by UserType, UserName "

            ' -- Load Team Type ----------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select sys.SubID As MainID, ISNULL(ur.SubDescr,sys.SubDescr) As MainDescr " & _
                " From SysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Where sys.GenID='35' And sys.MainID='00' And ISNULL(ur.numVal1,sys.numVal1)=1 And ISNULL(ur.numVal2,sys.numVal2)=1 " & _
                " Order by sys.AddOnInfo, sys.SubID "
            ' -- Load Asso Count ---------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select ah.AssociateTypeID, sys.SubDescr As AssociateTypeDs, Count(*) As NoOfAsso " & _
                " From vuwAssoDivision td " & _
                " Inner Join AssoHeader ah on ah.pRowID = td.AssoID " & _
                " Inner Join sysData22 sys on sys.GenID='31' And sys.SubID=ah.AssociateTypeID " & _
                " Where td.TeamID = '" & strpRowID & "' " & _
                " Group by ah.AssociateTypeID, sys.SubDescr " & _
                " Order by ah.AssociateTypeID "


            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            dtDtl = ds.Tables(1)
            dtTeamType = ds.Tables(2)
            dtAssoCount = ds.Tables(3)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drow = dtHdr.NewRow()
                drow.Item("pRowID") = strpRowID
                drow.Item("TeamDescr") = ""
                drow.Item("CoUserID") = ""
                drow.Item("CoUserName") = ""
                dtHdr.Rows.Add(drow)
            Else
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If

            'SetMode()
            If intMode = 1 Then
                If CommonFxn.User.ContactType > 0 Then Return False
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                intMode = IIf(CommonFxn.User.ContactType < 1 And CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If

            btnUpdate.Visible = intMode > 0

            Return True
        End Function
#End Region

#Region " Display Teams "
        Public Sub DisplayTeams()
            Dim intLoop As Integer
            For intLoop = 0 To dtTeamType.Rows.Count - 1
                DisplayOneTeam(dtTeamType.Rows(intLoop), intLoop)
            Next
        End Sub
        Public Sub DisplayOneTeam(ByVal drTeamType As DataRow, ByVal intTeamIndex As Integer)
            Dim strTeamTypeID As String
            Dim intExShowNoShow As FrontCommon.FormContentShow
            Dim drS() As DataRow

            strTeamTypeID = drTeamType.Item("MainID")
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Team" & strTeamTypeID & "")
            drS = dtDtl.Select("UserType = '" & strTeamTypeID & "'")

            '============== Heading Row ============================================================
            Response.Write("<table name='exHdrTeam" & strTeamTypeID & "' id='exHdrTeam" & strTeamTypeID & "' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' -- Plus / Minus Icon --------------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Team" & strTeamTypeID & "" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgTeam" & strTeamTypeID & "' id='exImgTeam" & strTeamTypeID & "' />")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------------

            ' -- Team Caption -------------------------------------------------------------
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Team" & strTeamTypeID & "' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Team" & strTeamTypeID & "" & Chr(34) & ")'>")
            Response.Write("" & Trim(drTeamType.Item("MainDescr")) & "")
            If drS.Length > 0 Then Response.Write(" [" & Format(drS.Length, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='button' name='btnSubTeam_AddRow" & strTeamTypeID & "' id='btnSubTeam_AddRow" & strTeamTypeID & "' onclick=SubTeam_TeamSelected('" & strTeamTypeID & "') style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdSubTeam_AddRowDs" & strTeamTypeID & "' id='hdSubTeam_AddRowDs" & strTeamTypeID & "' />")
            Response.Write("<input type='hidden' name='hdSubTeam_AddRowID" & strTeamTypeID & "' id='hdSubTeam_AddRowID" & strTeamTypeID & "' />")
            Response.Write("<input type='hidden' name='hdSubTeam_Records" & strTeamTypeID & "' id='hdSubTeam_Records" & strTeamTypeID & "' />")
            Response.Write("<input type='hidden' name='hdSubTeam_ListIndex" & strTeamTypeID & "' id='hdSubTeam_ListIndex" & strTeamTypeID & "' />")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------------

            ' -- Add Team -----------------------------------------------------------------
            Response.Write("<td nowrap id='exTeam" & strTeamTypeID & "' name='exTeam" & strTeamTypeID & "' " _
                & " align='right' valign='middle' class='BorderTopSilver BorderRightWhite' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode > 0 Then
                Response.Write("<input type='button' id='btnTeam_SubTeamHelp" & strTeamTypeID & "' name='btnTeam_SubTeamHelp" & strTeamTypeID & "' " _
                    & " class='InputTopButton AncHomePage' value='Add' onclick=javascript:SubTeam_SelectTeam('" & strTeamTypeID & "') />")
            End If
            Response.Write("&nbsp;</td>")
            ' -----------------------------------------------------------------------------

            ' -- Open Team Master ---------------------------------------------------------
            Response.Write("<td nowrap id='exTeam" & strTeamTypeID & "' name='exTeam" & strTeamTypeID & "' " _
                & " align='right' valign='middle' class='BorderTopSilver BorderRightWhite' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:left;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
            Response.Write("<input type='button' id='btnSubTeam_OpenTeamNAV" & strTeamTypeID & "' name='btnSubTeam_OpenTeamNAV" & strTeamTypeID & "' " _
                & " value='Team(s)' class='InputButton AncHomePage' onclick='javascript:jsCallMasterForm(" & Chr(34) & "TEAM" & Chr(34) & ", " & Chr(34) & strTeamTypeID & Chr(34) & ")' />")
            Response.Write("&nbsp;</td>")
            ' -----------------------------------------------------------------------------

            ' -- Top Button ---------------------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------------

            ' -- Close Btton --------------------------------------------------------------
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Team" & strTeamTypeID & "" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            ' -----------------------------------------------------------------------------
            Response.Write("</tr>")
            '=======================================================================================

            Response.Write("<tr id='exTeam" & strTeamTypeID & "' name='exTeam" & strTeamTypeID & "' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='7' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='SubTeam_Table_" & strTeamTypeID & "' name='SubTeam_Table_" & strTeamTypeID & "' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='7' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End Teams Table =======================================================
        End Sub
#End Region

#Region " Display Alliances "
        Public Sub DisplayAlliances()
            Dim intAssoLoop As Integer
            Dim strValue, strTeamDescr, strAnchor As String

            If Trim(strpRowID) = "" Or dtAssoCount.Rows.Count < 1 Or dtHdr.Rows.Count < 1 Then Exit Sub

            strTeamDescr = Replace(Replace(Trim(dtHdr.Rows(0).Item("TeamDescr")), "#", "%23"), "&", "%26")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr height='24'><td nowrap width='100%' align='center' valign='middle' class='yellow'>")
            For intAssoLoop = 0 To dtAssoCount.Rows.Count - 1
                strValue = Format(dtAssoCount.Rows(intAssoLoop).Item("NoOfAsso"), "##,##0") _
                    & " " & Trim(dtAssoCount.Rows(intAssoLoop).Item("AssociateTypeDs"))
                strAnchor = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                    & "/Reports/DtToHtml.aspx?ParamInfo=ASSO" & Trim(dtAssoCount.Rows(intAssoLoop).Item("AssociateTypeID")) _
                    & "&OptionID=301052000&CommunityID=&setDefValue=ASSO" & Trim(dtAssoCount.Rows(intAssoLoop).Item("AssociateTypeID")) _
                        & "|||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||||" & strpRowID & "|" _
                    & "&SetText=||||" & Trim(strTeamDescr) & "|&FullSetText=Division:" & Trim(strTeamDescr) _
                    & "&SearchID=hdParam&SearchText=hdParamText&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=1"

                If intAssoLoop > 0 Then Response.Write("<span class='questions'>&nbsp;|&nbsp;</span>")
                Response.Write("<a class='questions' target='_blank' href='" & strAnchor & "'>" & strValue & "</a>")
            Next
            Response.Write("</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim sQry As String
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = GetHeaderValue()
            blnDtlDirty = GetTeamDetails()
            ' ------------------------------------------------------------

            ' -- Server side Validations --------------------------------
            sQry = " Select TeamDescr from TeamHdr " & _
                  " Where pRowID <> '" & Trim(strpRowID) & "' " & _
                  " And TeamDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("TeamDescr")), "'", "''") & "' "
            ds = CommonFxn.GetData(sQry)

            If ds.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("" & ds.Tables(0).Rows(0).Item("TeamDescr") & " already exists!")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' == Save Header Information =============================================================================
            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save Header ---------------------------------------------
            If Trim(strpRowID) = "" Then
                strpRowID = CommonFxn.GenerateNewID("TeamHdr")
                'Inserting the Data
                sQry = "Insert into TeamHdr ( pRowID, LocID, TeamDescr, CoUserID, recDirty, recEnable, recUser ) " & _
                    " Values ( '" & Trim(strpRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("TeamDescr"), "'", "''") & "', " & _
                    " '" & Trim(dtHdr.Rows(0).Item("CoUserID")) & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "') "
                If CommonFxn.ExecuteQuery(sQry) < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert the Team Header record!")
                    Exit Sub
                End If
            ElseIf blnHdrDirty Then
                sQry = " Update TeamHdr set TeamDescr = '" & Replace(dtHdr.Rows(0).Item("TeamDescr"), "'", "''") & "', " & _
                      " CoUserID = '" & Trim(dtHdr.Rows(0).Item("CoUserID")) & "', " & _
                      " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                      " Where pRowID = '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(sQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update the Team Header record!")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------
            ' =========================================================================================================

            ' -- Save Team List ------------------------------------------
            If blnDtlDirty Then
                If Not SaveTeamList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not set Team Deatail Record!")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------
            '' ===========================================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()

        End Sub
        Private Function SaveTeamList() As Boolean
            Dim iLoop As Integer
            Dim strNewID, strQry As String

            For iLoop = 0 To dtDtl.Rows.Count - 1
                strQry = " Select pRowID From TeamDtl " & _
                    " Where TeamHdrID = '" & Trim(strpRowID) & "' " & _
                    "       And UserType = '" & Trim(dtDtl.Rows(iLoop).Item("UserType")) & "' " & _
                    "       And SubTeamID = '" & Trim(dtDtl.Rows(iLoop).Item("SubTeamID")) & "' "
                ds = CommonFxn.GetData(strQry)

                If ds.Tables(0).Rows.Count < 1 And Val(dtDtl.Rows(iLoop).Item("IsSelected")) > 0 Then
                    strNewID = CommonFxn.GenerateNewID("TeamDtl")
                    strQry = "Insert into TeamDtl (pRowID, LocID, TeamHdrID, SubTeamID, UserID, UserType, recDirty, recEnable, recUser) " & _
                        " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', " & _
                        " '" & Trim(dtDtl.Rows(iLoop).Item("SubTeamID")) & "', " & _
                        " '" & Trim(dtDtl.Rows(iLoop).Item("UserID")) & "', " & _
                        " '" & Trim(dtDtl.Rows(iLoop).Item("UserType")) & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                ElseIf ds.Tables(0).Rows.Count > 0 And Val(dtDtl.Rows(iLoop).Item("IsSelected")) < 1 Then
                    strQry = "Delete TeamDtl Where pRowID = '" & ds.Tables(0).Rows(0).Item("pRowID") & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            Return True
        End Function

        Private Function GetHeaderValue() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamDescr", Trim(Request("txtTeamDescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CoUserName", Trim(Request("txtTeamCord")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CoUserID", Trim(Request("hdCordID")), blnDirty)
            ' --------------------------------------------------------------------
            Return blnDirty
        End Function
        Private Function GetTeamDetails() As Boolean
            Dim dr0(), ndr As DataRow
            Dim arr(), arrRow() As String
            Dim intType As Integer
            Dim blnDirty As Boolean = False

            If Trim(Request("hdSaveDtl")) = "" Then Return True

            arrRow = Split(Request("hdSaveDtl"), "|~!")
            If IsNothing(arrRow) Then Return True

            For intType = 0 To arrRow.Length - 1
                arr = Split(arrRow(intType), "!~|")
                If arr.Length < 6 Then ReDim Preserve arr(5)
                If Trim(arr(0)) = "" Or Trim(arr(1)) = "" Then Continue For

                dr0 = dtDtl.Select("UserType='" & Trim(arr(0)) & "' AND SubTeamID='" & Trim(arr(1)) & "'")
                If dr0.Length < 1 Then
                    ndr = dtDtl.NewRow()
                    ndr.Item("pRowID") = ""
                    ndr.Item("UserType") = Trim(arr(0))
                    ndr.Item("SubTeamID") = Trim(arr(1))
                    ndr.Item("UserName") = Trim(arr(2))
                    ndr.Item("UserID") = Trim(arr(3))
                    ndr.Item("IsSelected") = Val(arr(5))
                    ndr.Item("recDirty") = 1
                    dtDtl.Rows.Add(ndr)
                    blnDirty = True
                Else
                    If Val(dr0(0).Item("IsSelected")) <> Val(arr(5)) Then
                        dr0(0).Item("IsSelected") = Val(arr(5))
                        dr0(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            Return blnDirty
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) & Trim(strRemoveStatus) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode) 
        End Sub
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_SubTeamList() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript = "SubTeam_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtDtl.Rows.Count - 1
                strSomeScript &= "SubTeam_addItem('" & Trim(dtDtl.Rows(iLoop).Item("UserType")) & "', " _
                    & " '" & Replace(Trim(dtDtl.Rows(iLoop).Item("UserName")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtDtl.Rows(iLoop).Item("SubTeamID")) & "', " _
                    & " '" & Trim(dtDtl.Rows(iLoop).Item("UserID")) & "', " _
                    & " '" & Trim(dtDtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Val(dtDtl.Rows(iLoop).Item("IsSelected")) & "');" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Same Sub Team Details ------------------------------------------------------------
            strSomeScript &= "function SaveSubTeamData() { " & vbNewLine _
                & " SetValueByID('hdSaveDtl', '', '');" & vbNewLine
            For iLoop = 0 To dtTeamType.Rows.Count - 1
                strSomeScript &= "if(!SubTeam_Save('" & Trim(dtTeamType.Rows(iLoop).Item("MainID")) & "')) return false;" & vbNewLine
            Next
            strSomeScript &= "     return true;" & vbNewLine _
                & "} " & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            '' strSomeScript &= "SubTeamMember_SetIndex(SubTeamMember_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TeamEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('TEAMENTRY', TeamEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- Sub Team List ---------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("TeamEntry_JS", "TeamEntry.js")
            sbScript.Append(BuildClientSideScript_SubTeamList())
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function SaveData() {" & vbNewLine)
            sbScript.Append("   var oTxt;" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtTeamDescr');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Division (Team or Business Unit) Description.'); oTxt.focus(); return false; }" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtTeamCord');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please select " & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")), "'", "&#39;") & ".'); oTxt.focus(); return false; }" & vbNewLine)      '' 

            sbScript.Append("  if(!SaveSubTeamData()) return false;" & vbNewLine)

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
