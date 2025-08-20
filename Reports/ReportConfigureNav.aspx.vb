Namespace BuyerEaseBH

    Partial Class ReportConfigureNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public strpRowID, strMoreCritarea, arrCriteria(), arrMoreCriteria, strSetText, strSelectionCriteria, strOptionID As String
        Public strRemoveStatus, strParamString, strParamText, arrParamString(), strValue As String

        Public ds As DataSet, DtHdr, TblShortcuts As DataTable
        Public intDtFormat, intOpenMode, intloop As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(ReportConfigureNav))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")
            strpRowID = Request("pRowID")
            strParamString = Trim(Request("ParamInfo"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Advance Search String -------------------------------------
            'If Trim(Request("hdLoadStyleID")) <> "" Then strStyleID = Trim(Request("hdLoadStyleID"))
            ' --------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intloop = 81 To 99
                If Trim(arrParamString(intloop)) <> "" And InStr(Trim(arrParamString(intloop)), "'") < 1 Then
                    arrParamString(intloop) = "'" & Replace(arrParamString(intloop), ",", "','") & "'"
                End If
            Next
            ' -----------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            TblShortcuts = LoadData()
            'ButtDisable.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DISABLE selected Items?') ")
            'ButtEnable.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to ENABLE selected Items?')")
            'ButtRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE selected Items?')")

            Me.Title = "Report Configuration"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub

        Private Function LoadData() As DataTable
            Dim strQry As String

            strQry = "SELECT USR.RepID, USR.pRowID, USR.RepName, USR.ReportString, " & _
                " ISNULL(USR.ReportGroupID,'') As ReportGroupID, ISNULL(gm.MainDescr,'') As ReportGroupName, " & _
                " USR.recDT, USR.userDtFormat, ISNULL(USR.ReportText,'') As ReportText, " & _
                " ISNULL(USR.MoreCriteria,'') As MoreCriteria, ISNULL(USR.ReportFooter,'') As ReportFooter, USR.RecEnable,  " & _
                " '' as onDemand, '' as onEmail, USR.NextDue as NextDueDate " & _
                " FROM UserReports USR " & _
                " LEFT JOIN GenMst gm on gm.pGenRowID = USR.ReportGroupID " & _
                " WHERE 1=1 "

            ' -- Quick Search ------------------------------------------
            If Trim(txtSearch.Value) <> "" OrElse Trim(arrParamString(47)) <> "" Then
                strValue = IIf(Trim(arrParamString(47)) = "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                strQry &= " And (USR.RepName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " OR USR.ReportFooter Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " OR gm.MainDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " OR USR.pRowID IN (SELECT vw.URepID " & _
                    "                   FROM vwUserReportOnDemand vw " & _
                    "                   WHERE vw.URepID = USR.pRowID  " & _
                    "                       AND vw.UserName LIKE '%" & Replace(strValue, "'", "''") & "%'" & _
                    "                   ) " & _
                    " OR USR.pRowID IN (Select URepID " & _
                    "           From UserReportonEmail URE " & _
                    "           Left Join EmailAddressBook EmlVew On rtrim(EmlVew.EmailType)= URE.UserType  " & _
                    "           And rtrim(EmlVew.EmailTypeID) = URE.UserEmailRef " & _
                    "           Where  IsNulL(EmlVew.EmailAddress, Isnull(URE.UserEmail,'')) " & _
                    "           Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    "           ) " & _
                    " )"

            End If
            ' ----------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ------------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1          ' 1 - Date Of Creation or Modification;
                    strQry &= " And USR.RecDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, USR.RecDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case 2          ' 2 - Next Due Date
                    strQry &= " And USR.NextDue >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, USR.NextDue) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ------------------------------------------

            ' -- Type --------------------------------------------------
            Select Case Val(arrParamString(25))
                Case 1        ' Login User
                    strQry &= " And (USR.pRowID in(Select URepID from vwUserReportOnDemand " & _
                              "                      where UserID ='" & CommonFxn.User.ID & "')" & _
                              "       Or  USR.pRowID in (Select uRepID from UserReportonEmail " & _
                              "                     where UserEmailRef='" & CommonFxn.User.ID & "'))"
                Case Else        'All
            End Select
            '-----------------------------------------------------------

            ' -- Status ------------------------------------------------
            Select Case Val(arrParamString(26))
                Case 1        ' Enable
                    strQry &= " And USR.recEnable = 1 "
                Case 2        ' Disable
                    strQry &= " And  USR.RecEnable = 0 "
                Case Else        'All
            End Select
            '-----------------------------------------------------------

            ' -- On Demand ---------------------------------------------
            If Trim(arrParamString(45)) <> "" Then
                strValue = ""
                If Val(arrParamString(29)) < 999 Then strValue = " AND vw.ContactType = " & IIf(Val(arrParamString(29)) > 99, 0, Val(arrParamString(29))) & " " ' 0 - Employee; 1 - Customer; 2 - Vendor
                If Val(arrParamString(29)) > 99 Then
                    Select Case Val(arrParamString(29))
                        Case 100                            ' Team Coordinator
                            strValue &= " AND vw.UserID in (SELECT TeamHdr.CoUserID FROM TeamHdr " & _
                                                " WHERE TeamHdr.CoUserID = vw.UserID) "

                        Case 101, 102, 103, 104, 105        ' 101~MR|102~LR|103~QR|104~QPA|105~SM
                            strValue &= " AND vw.UserID IN (SELECT sh.HeadUserID FROM SubTeamHeader sh " & _
                                                " WHERE CONVERT(INT,sh.UserType) = " & (Val(arrParamString(29)) - 100) & " " & _
                                                " AND sh.HeadUserID = vw.UserID) "
                        Case 106                            ' Other
                            strValue &= " AND vw.UserID IN (SELECT sh.HeadUserID FROM SubTeamHeader sh " & _
                                                " WHERE CONVERT(INT,UserType) NOT IN (1,2,3,4,5) " & _
                                                " AND sh.HeadUserID = vw.UserID) "
                    End Select
                End If
                strQry &= " AND USR.pRowID IN (SELECT vw.URepID " & _
                    "                   FROM vwUserReportOnDemand vw " & _
                    "                   WHERE vw.URepID = USR.pRowID  " & _
                    "                   AND vw.UserName LIKE ('%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                    "                   " & strValue & " " & _
                    "                   ) "
            End If
            '-----------------------------------------------------------

            ' -- On Email  ---------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                ' Daily~1|Monthly~2|Weekly~3
                If Val(arrParamString(30)) > 0 Then strQry &= " AND USR.ScheduleType = " & Val(arrParamString(30)) & " "

                strQry &= " AND USR.pRowID IN " & _
                    "        ( " & _
                    "            SELECT URE.URepID From UserReportonEmail URE " & _
                    "            LEFT JOIN EmailAddressBook EmlVew On EmlVew.EmailType= URE.UserType AND EmlVew.EmailTypeID = URE.UserEmailRef " & _
                    "            WHERE USR.pRowID = URE.URepID  " & _
                    "                 AND ISNULL(EmlVew.EmailAddress, ISNULL(URE.UserEmail,'')) LIKE ('%" & Replace(Trim(arrParamString(46)), "'", "''") & "%') " & _
                    "        ) "
            End If
            '-----------------------------------------------------------

            ' -- Selection Criteria ------------------------------------
            strQry &= FrontObject.GetMultiSelectionHelp("USR.RepID", Trim(arrParamString(86)))
            strQry &= FrontObject.GetMultiSelectionHelp("USR.ReportGroupID", Trim(arrParamString(87)))
            '-----------------------------------------------------------

            '-----------------------------------------------------------
            strQry &= " ORDER BY ISNULL(gm.numVal1,0), ISNULL(gm.MainDescr,''), USR.RepName "

            strQry &= "         " & Chr(253) & "            " & _
                      " Select URD.pRowID, IsNull(URD.URepID,'') As URepID, IsNull(UMSt.UserName,'') As UserName,  " & _
                      " IsNull(URD.UserID,'') As UserID, IsNull(URD.ShownType,'') As ShownType,  URD.recDirty,  " & _
                      " URD.recEnable, URD.recUser, URD.recDt, 0 As RemoveFlag " & _
                      " From UserReportonDemand URD " & _
                      " Left Join Usermaster UMSt On UMSt.pUserID = URD.UserID "

            strQry &= "         " & Chr(253) & "            " & _
                      " Select URE.pRowID, IsNull(URE.URepID,'') As URepID,  IsNull(URE.UserType,'') As UserType,  " & _
                      " IsNulL(EmlVew.EmailAddress, URE.UserEmail) As UserEmail, " & _
                      " IsNull(URE.UserEmailRef, '') As UserEmailRef,IsNull(EmlVew.DisplayName,'') As DisplayName," & _
                      " URE.recDirty, URE.recEnable, URE.recUser, URE.recDt, 0 As RemoveFlag   " & _
                      " From UserReportonEmail URE   " & _
                      " Left Join EmailAddressBook EmlVew On rtrim(EmlVew.EmailType)= rtrim(URE.UserType)   " & _
                      "     And EmlVew.EmailTypeID = URE.UserEmailRef "

            ds = CommonFxn.GetData(strQry)
            '-----To Build on Demand and on Email String----------------

            '-----------------------------------------------------------
            Dim drDemand(), drEmail() As DataRow
            Dim i, intDemandLoop, intEmailLoop As Integer
            Dim TempOnDemand, TempOnEmail As String

            If ds.Tables(0).Rows.Count > 0 Then
                For i = 0 To ds.Tables(0).Rows.Count - 1
                    TempOnDemand = ""
                    TempOnEmail = ""
                    '--------To Build OnDemand String-------------------
                    drDemand = ds.Tables(1).Select("URepID='" & Trim(ds.Tables(0).Rows(i).Item("pRowID") & "") & "'") 'To get Records For particular Hdr ID
                    If drDemand.Length > 0 Then
                        For intDemandLoop = 0 To drDemand.Length - 1
                            If Trim(drDemand(intDemandLoop).Item("UserName")) <> "" Then
                                If InStr(TempOnDemand, Trim(drDemand(intDemandLoop).Item("UserName"))) < 1 Then
                                    TempOnDemand &= IIf(Trim(TempOnDemand) = "", "", ", ") & Trim(drDemand(intDemandLoop).Item("UserName"))
                                End If
                            End If
                        Next
                        ds.Tables(0).Rows(i).Item("onDemand") = Trim(TempOnDemand)
                    End If
                    '---------------------------------------------------

                    '----To Build On Email String-----------------------
                    drEmail = ds.Tables(2).Select("URepID='" & Trim(ds.Tables(0).Rows(i).Item("pRowID") & "") & "'") 'To get Records For particular Hdr ID
                    If drEmail.Length > 0 Then
                        For intEmailLoop = 0 To drEmail.Length - 1
                            If Trim(drEmail(intEmailLoop).Item("UserEmail")) <> "" Then
                                If InStr(TempOnEmail, Trim(drEmail(intEmailLoop).Item("UserEmail"))) < 1 Then
                                    TempOnEmail &= IIf(Trim(TempOnEmail) = "", "", ", ") & Trim(drEmail(intEmailLoop).Item("UserEmail"))
                                End If
                            End If
                        Next
                        ds.Tables(0).Rows(i).Item("onEmail") = Trim(TempOnEmail)
                    End If
                    '---------------------------------------------------
                Next
            End If
            '-----------------------------------------------------------
            LoadData = ds.Tables(0)
            '------To Compute Total Number of Pages --------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(ds.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            '-----------------------------------------------------------
        End Function

#Region " Delete, Disable, Enable, User, Report Group "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk(), strAddOnParamID, strAddOnParamDs As String

            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            iAction = Val(Request("hdBulkActionType"))

            strAddOnParamID = Trim(Request("hdBulkUpdateAddParamID"))
            strAddOnParamDs = Trim(Request("hdBulkUpdateAddParamDs"))
            If (iAction = 5 OrElse iAction = 6) AndAlso Trim(strAddOnParamID) = "" Then
                Exit Sub
            End If

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")
            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then
                    If intJobDone >= 0 Then
                        '-Remove Column
                        strQry = " Delete From UserRepColumn Where URepID = '" & Trim(arrChk(0)) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), "Deletion", "UserRepColumn")
                    End If

                    'Remove from User OnDemand
                    If intJobDone >= 0 Then
                        strQry = " Delete From UserReportonDemand Where URepID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), "Deletion", "UserReportonDemand")
                    End If

                    'Remove from User OnEmail
                    If intJobDone >= 0 Then
                        strQry = " Delete From UserReportonEmail Where URepID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "UserReportonEmail")
                    End If

                    'Remove from UserReport
                    If intJobDone >= 0 Then
                        strQry = "Delete From UserReports where pRowID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), "Deletion", "UserReports")
                    End If
                ElseIf iAction = 5 Then     'Add User
                    If intJobDone >= 0 Then
                        intJobDone = AddUserToReport(Trim(arrChk(0)), strAddOnParamID)
                    End If
                ElseIf iAction = 6 Then     'Add Report Group
                    If intJobDone >= 0 Then
                        intJobDone = IIf(Trim(AddReportGroupToReport_SaveViaAjax(Trim(arrChk(0)), strAddOnParamID)) <> "", -1, 0)
                    End If
                ElseIf iAction = 1 OrElse iAction = 2 Then
                    'update User Report
                    If intJobDone >= 0 Then
                        strQry = "Update UserReports Set recEnable = " & (iAction - 1) & " " & _
                            " Where pRowID='" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), IIf(iAction < 2, "Disabled", "Enabled"), "UserReports")
                    End If

                    'Update on Demand
                    If intJobDone >= 0 Then
                        strQry = "Update UserReportonDemand Set recEnable = " & (iAction - 1) & " " & _
                            " Where uRepID='" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), IIf(iAction < 2, "Disabled", "Enabled"), "UserReportonDemand")

                    End If

                    'Udate On Email
                    If intJobDone >= 0 Then
                        strQry = "Update UserReportOnEmail Set recEnable = " & (iAction - 1) & " " & _
                        " Where uRepID='" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), IIf(iAction < 2, "Disabled", "Enabled"), "UserReportOnEmail")

                    End If
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone >= 0, 1, 0) & "`" & FrontObject.removeZeros(Trim(arrChk(0)), 3)
            Next
            TblShortcuts = LoadData()
        End Sub

        Private Function AddUserToReport(ByVal sRepID As String, ByVal sUserID As String) As Int16
            If Trim(sRepID) = "" OrElse Trim(sUserID) = "" Then Return -1
            Dim sQry, sNewID As String
            If Val(FrontObject.RetrieveInfo("UserReports", " pRowID = '" & Trim(Replace(sRepID, "'", "''")) & "'", "AllUsers")) > 0 Then Return -1
            sNewID = FrontObject.RetrieveInfo("UserReportonDemand", " URepID = '" & Trim(Replace(sRepID, "'", "''")) & "' AND UserID = '" & sUserID & "' ", "pRowID")
            If Trim(sNewID) <> "" Then Return -1

            sNewID = CommonFxn.GenerateNewID("UserReportonDemand")
            sQry = "INSERT INTO UserReportonDemand (pRowID, LocID, URepID, UserID, ShownType, recDirty, recEnable, recUser, recDt) " & _
                " VALUES('" & sNewID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & Trim(sRepID) & "','" & Trim(sUserID) & "', 0, 1, 1, '" & CommonFxn.User.ID & "', GETDATE() ) "
            Return CommonFxn.ExecuteQuery(sQry)
        End Function

        'Private Sub ButtDisable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtDisable.ServerClick
        '    DelEnableDisable(0)
        '    TblShortcuts = LoadData()
        'End Sub
        'Private Sub ButtEnable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtEnable.ServerClick
        '    DelEnableDisable(1)
        '    TblShortcuts = LoadData()
        'End Sub
        'Private Sub DelEnableDisable(ByVal intRecEnable As Int16)
        '    Dim StrQry, arrCheck(), arrChk() As String
        '    Dim intLoop, intCanDelete As Int16

        '    arrCheck = Request.Form.GetValues("chkRemAdd")
        '    If IsNothing(arrCheck) Then Exit Sub

        '    For intLoop = 0 To UBound(arrCheck)
        '        arrChk = Split(arrCheck(intLoop), "|")
        '        If arrChk.Length < 1 Then ReDim Preserve arrChk(0)

        '        intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
        '        If intCanDelete < 0 Then
        '            SetRemoveStatus(0, "DB Connectivity Failed!")
        '            Exit Sub
        '        End If

        '        'update User Report
        '        If intCanDelete >= 0 Then
        '            StrQry = "Update UserReports Set recEnable = " & intRecEnable & " " & _
        '                " Where pRowID='" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(StrQry, Trim(arrChk(0)), IIf(intRecEnable = 0, "Disabled", "Enabled"), "UserReports")
        '        End If

        '        'Update on Demand
        '        If intCanDelete >= 0 Then
        '            StrQry = "Update UserReportonDemand Set recEnable = " & intRecEnable & " " & _
        '                " Where uRepID='" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(StrQry, Trim(arrChk(0)), IIf(intRecEnable = 0, "Disabled", "Enabled"), "UserReportonDemand")

        '        End If

        '        'Udate On Email
        '        If intCanDelete >= 0 Then
        '            StrQry = "Update UserReportOnEmail Set recEnable = " & intRecEnable & " " & _
        '            " Where uRepID='" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(StrQry, Trim(arrChk(0)), IIf(intRecEnable = 0, "Disabled", "Enabled"), "UserReportOnEmail")

        '        End If

        '        If intCanDelete >= 0 Then
        '            CommonFxn.ExecuteQuery("Commit Tran")
        '        Else
        '            SetRemoveStatus(0, "Could Not Update ")
        '            CommonFxn.ExecuteQuery("Rollback Tran")
        '        End If
        '    Next
        'End Sub
        'Private Sub ButtRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtRemove.ServerClick
        '    Dim strQry, arrCheck(), arrChk() As String
        '    Dim intLoop, intCanDelete As Int16

        '    arrCheck = Request.Form.GetValues("chkRemAdd")
        '    For intLoop = 0 To UBound(arrCheck)
        '        arrChk = Split(arrCheck(intLoop), "|")
        '        If arrChk.Length < 1 Then ReDim Preserve arrChk(0)

        '        intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
        '        If intCanDelete < 0 Then
        '            Exit Sub
        '        End If

        '        If intCanDelete >= 0 Then
        '            '-Remove Column
        '            strQry = " Delete From UserRepColumn Where URepID = '" & Trim(arrChk(0)) & "' "
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), "Deletion", "UserRepColumn")
        '        End If


        '        'Remove from User OnDemand
        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From UserReportonDemand Where URepID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), "Deletion", "UserReportonDemand")
        '        End If

        '        'Remove from User OnEmail
        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From UserReportonEmail Where URepID = '" & arrChk(0) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "UserReportonEmail")
        '        End If

        '        'Remove from UserReport
        '        If intCanDelete >= 0 Then
        '            strQry = "Delete From UserReports where pRowID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), "Deletion", "UserReports")
        '        End If
        '        If intCanDelete >= 0 Then
        '            CommonFxn.ExecuteQuery("Commit Tran")
        '            SetRemoveStatus(1, FrontObject.removeZeros(Trim(arrChk(0)), 3))
        '        Else
        '            CommonFxn.ExecuteQuery("Rollback Tran")
        '            SetRemoveStatus(0, FrontObject.removeZeros(Trim(arrChk(0)), 3))
        '        End If
        '    Next
        '    TblShortcuts = LoadData()
        'End Sub
        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub
#End Region

#Region " Save Via Ajax "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function AddReportGroupToReport_SaveViaAjax(ByVal sRepID As String, ByVal sRepGroupID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            If Trim(sRepID) = "" OrElse Trim(sRepGroupID) = "" Then Return "Error. Incorrect Parameters."

            If CommonFxn.ExecuteQuery("UPDATE UserReports SET ReportGroupID = '" & Trim(sRepGroupID) & "' WHERE pRowID = '" & Trim(sRepID) & "' ") < 0 Then
                Return "Error. Could not update Report Group Name."
            End If

            Return ""
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ReportConfigureNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('REPORTCONFIGURENAV', ReportConfigureNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '------------------------------------------------------------------------

            '---- Global Variable Intialization for C1 Wondow Object ---------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------------

            '------ Bulk Action Start -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemAdd_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemAdd_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Item.'); return; }" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)

            sbScript.Append("   if(iAction == 5 || iAction == 6) {" & vbNewLine)        ' 5~User|6~Report Group
            sbScript.Append("       jsOpenHelp(((iAction > 5) ? '38' : '36'), 'hdBulkUpdateAddParamDs', 'hdBulkUpdateAddParamID', '" & btnBulkUpdate.ClientID & "', '', -1, 0, ''); " & vbNewLine)
            sbScript.Append("       return; " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {                      // - Hold; Close; Approve; Rework; Update CBM..." & vbNewLine)
            sbScript.Append("       if(!confirm('Are you sure to ' + sAction + ' the selected Items(s)?')) return;" & vbNewLine)
            sbScript.Append("       SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '-------------------------------------------------------------------------------

            ' ---- Set Report Group --------------------------------------------------------
            sbScript.Append("function jsAddReportGroupToReport_SaveViaAjax(iRow){" & vbNewLine)
            sbScript.Append("  if (AjaxObj == null) return;" & vbNewLine)
            sbScript.Append("  var sRepID, sRepGroupID, sRepGroupDs, sRtnVal, sMsg = ''; " & vbNewLine)
            sbScript.Append("  sRepID = GetValueByID('hdReportID_' + iRow); " & vbNewLine)
            sbScript.Append("  sRepGroupID = GetValueByID('hdReportGroupID_' + iRow); " & vbNewLine)
            sbScript.Append("  if(IsBlank(sRepID) || IsBlank(sRepGroupID)) return;" & vbNewLine)
            sbScript.Append("  sRtnVal = AjaxObj.AddReportGroupToReport_SaveViaAjax(sRepID, sRepGroupID);" & vbNewLine)
            sbScript.Append("  if (sRtnVal == null || sRtnVal.value == null)" & vbNewLine)
            sbScript.Append("    sMsg = 'Error.Could not update Report Group.';" & vbNewLine)
            sbScript.Append("  else sMsg = sRtnVal.value; " & vbNewLine)
            sbScript.Append("  if(!IsBlank(sMsg)){ " & vbNewLine)
            sbScript.Append("       alert(sMsg); " & vbNewLine)
            sbScript.Append("  }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '-------------------------------------------------------------------------------

            '------ Open Configuration Report ----------------------------------------------
            sbScript.Append("function OpenConfiguration(jRepID, jRepName, jRowID, jRepString, jRepText, jMoreCriteria) {" & vbNewLine)
            sbScript.Append("   window.open('../Helps/ConfigureReport.aspx?ParamInfo=' + jRepID + '&OptionID=" & strOptionID & _
                                "&Mode=1&RepName=' + jRepName + '&setDefValue=' + jRepString + '&SetText=' + jRepText + '&SearchID=&SearchText=" & _
                                "&MoreCriteria=' + jMoreCriteria + '&pRowId=' + jRowID);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '-------------------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace
