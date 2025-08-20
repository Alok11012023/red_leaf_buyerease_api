
Imports C1.Web.UI.Controls.C1Menu
Imports System.Reflection
Namespace BuyerEaseBH

    Partial Class TaskCalendar
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtFormConfig As DataTable
        Public dt_TaskList, dt_TNA, dtPOTeam, dtTemp, dtTnADtl As DataTable
        Public strOptionID, strRemoveStatus, strQry, strCommunityID, strCaptionConfigPrefix, strAuditLog, strParamString, strParamText, arrParamString() As String
        Public strPageHeading, sWeeklyOff As String


        Public intTotalPages, intSelectedPage, intPageSize, intCloseMe, intDtFormat, iOverDueTask, iPendingTask, intLoadUserSelection As Integer

        Public strAssoCombo, strTeamCombo, strTeamMemberCombo, strSubMember, strUserTeam As String

        Public blnRefresh, blnTarget, blnActual, blnActualSys, blnTargetTemp, blnActualTemp, blnActualSysTemp, IsPOApprovalEnabled, blnIsTeam, blnIsLastSATeam, _
            blnIsNextSATeam, blnViewCommentLog As Boolean

        Public intLastActivityAssoType As Integer

        Public blnShowCommercialInfo, blnShowCustomer As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

#Region "Event Calendar Page Load"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(TaskCalendar))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            strCommunityID = Trim(Request("CommunityID"))

            'Task Calneder ---------------------By Deepak(DK)
            strOptionID = Trim(Request("OptionID"))
            'strOptionID = "302009000"
            strPageHeading = "Task Calendar"
            sWeeklyOff = CommonFxn.Company.Company.Item("WeeklyOff")
            'Task Calneder ---------------------By Deepak(DK)




            If Not CommonFxn.CheckUserState(Request.RawUrl, Trim(strOptionID)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If


            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")



            
            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("TaskCalendar", strParamText)
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            Session("AdvanceSearchArray") = arrParamString
            ' -- Advance Search String -----------------------------------------

            If Not LoadDataTables("-1") Then ' Load All

            End If

            ErrorCode2Msg()

            Me.Title = strPageHeading

        End Sub


        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender

            dtFormConfig = FrontObject.GetFormConfig("CALENDAR")
            ' ----- Build Client Side Script -----------------------------------
            BuildClientSideScript()
            ' ------------------------------------------------------------------
        End Sub

        'Private Sub RandomAlphaGenerate()
        '    Dim iLIndex, iNIndex, iCLength As Integer
        '    Dim validchars As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
        '    Dim LChar As String = "ZZ"
        '    Dim NChar, RChar As String
        '    iCLength = LChar.Length
        '    If iCLength > 1 Then LChar = LChar.Substring(0, 1)
        '    iLIndex = validchars.IndexOf(LChar)
        '    If iLIndex = 25 Then
        '        iCLength = iCLength + 1
        '        iNIndex = 0
        '    Else
        '        iNIndex = iLIndex + 1
        '    End If
        '    NChar = validchars(iNIndex)

        '    For i = 0 To iCLength - 1
        '        RChar &= NChar
        '    Next


        'End Sub

#End Region

#Region "Ajax Method"

#Region " Save Data "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function Update_Task(ByVal sRow_ID As String, ByVal sCompleteDate As String, ByVal iTask_ID As Integer, ByVal sTnADetails As String, ByVal User As String) As String
            Dim sReturnStr, Qry As String
            sReturnStr = "" : Qry = ""
            CommonFxn = Session("CommonFxn")
            POFxn = New POClass(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn)

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                Return "DB connectivity failed!"
            End If

            If iTask_ID = 0 Then
                'Qry = " Update POTnA Set " & _
                '       " ActualDt = " & CommonFxn.DateCheck.GetStr2DateToSave(sCompleteDate) & ", " & _
                '       " recDirty = 1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                '       " Where pRowID = '" & sRow_ID & "' "
                If Not SaveTnADetails(sTnADetails) Then
                    Return "Could not update UserTask record!"
                End If

            ElseIf iTask_ID = 1 Then

                Qry = " Update UserTaskDtl Set " & _
                       " CompleteDt = " & CommonFxn.DateCheck.GetStr2DateToSave(sCompleteDate) & ", " & _
                       " recDirty = 1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                       " Where pRowID = '" & sRow_ID & "' "

                If CommonFxn.ExecuteQuery(Qry, sRow_ID, "Updation of User Task information", "UserTaskDtl") < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Return "Could not update UserTask record!"
                End If

            End If
            CommonFxn.ExecuteQuery("Commit Tran")


            Qry = SQUery(2, sCompleteDate, sCompleteDate, 0, User)
            '--- Load User's Team String ------------------------------------------------
            Qry &= "     " & Chr(253) & "        " & _
                " Select SubTeamID from UserTeams Where UserID = '" & CommonFxn.User.ID & "' Group by SubTeamID "

            '--- Load PO Team List-------------------------------------------------------
            Qry &= "     " & Chr(253) & "        "
            Qry &= GetPOTeamList()
            ' ---------------------------------------------------------------------------
            DataSet = CommonFxn.GetData(Qry)
            Session("CalendarTask") = DataSet

            Return "Y"
        End Function

        Private Function SaveTnADetails(ByVal sTnADetails As String) As Boolean
            Dim strTemp, arrTemp(), arrVal() As String

            Dim i As Integer
            Dim blnCanActual As Boolean

            'Updating the DataTable
            strTemp = Trim(sTnADetails)
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")


                ' ----- Build Update TnA Query ---------------------------------

                'SaveTargetRevisionLog(dtTnADtl.Rows(i))

                If InStr("__5__6__7__8__", "_" & Format(Val(arrVal(2)), "0") & "_") > 0 Then
                    If Val(Mid(arrVal(18), 2, 1)) > 0 Then
                        SaveThisNGetNextSubActivity(arrVal, 0)
                    ElseIf Val(arrVal(21)) > 0 Then
                        DeleteLastSubActivity(arrVal)
                    End If
                End If

                strQry = " Update POTnA set "

                blnCanActual = IIf(Trim(arrVal(1)).Substring(0, 3) = "SYS", arrVal(26), arrVal(25))
                If blnCanActual Then
                    strQry &= " StartActualDt = " & IIf(Val(arrVal(22)) > 0, "null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(7))))) & ", "
                    strQry &= " ActualDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(6)))) & ", "
                End If

                strQry &= " ReqdQty = " & Val(arrVal(10)) & ", " & _
                    " ProdCapacity = " & Val(arrVal(11)) & ", " & _
                    " MachineQty = " & Val(arrVal(24)) & ", " & _
                    " Remarks = '" & Replace(Trim(arrVal(3)), "'", "''") & "', " & _
                    " SubTeamID = '" & Trim(arrVal(8)) & "', " & _
                    " JointResponsibilityID = '" & Format(Val(arrVal(9)), "00") & "' , " & _
                    " PlanDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(12)))) & ", " & _
                    " SubTeamMemberID = " & IIf(Trim(arrVal(14)) = "", "null", "'" & Trim(arrVal(14)) & "'") & ", " & _
                    " SubActDueID = " & IIf(Trim(arrVal(15)) = "", "null", "'" & Trim(arrVal(15)) & "'") & ", " & _
                    " SubActEstimatedDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(16)))) & ", " & _
                    " recDirty = 1, recEnable = 1, recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                    " Where pRowID = '" & Trim(arrVal(0)) & "' "

                If CommonFxn.ExecuteQuery(strQry, Trim(arrVal(0)), "Updation", "POTnA") < 0 Then
                    ErrorCode2Msg("Could not update Task Calendar")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return False
                End If

                'If Val(dtTnADtl.Rows(i).Item("ActivityType")) = 3 Then
                '    UpdateItemCostsheet(dtContextInfo.Rows(0).Item("ItemID"), dtTnADtl.Rows(i).Item("ActivityID"), dtTnADtl.Rows(i).Item("ProdCapacity"))
                'End If
                'If Val(dtTnADtl.Rows(i).Item("IsCommonActivity")) > 0 Then
                '    POFxn.UpdateCommonActivityDates(dtContextInfo.Rows(0), dtTnADtl.Rows(i))
                'End If

                ' --------------------------------------------------------------

            Next
            Return True
        End Function

        Public Function SaveThisNGetNextSubActivity(ByRef arrVal() As String, ByVal iPOType As Integer) As Boolean
            Dim intAddDays As Integer
            Dim strSAQry, strSANewRowID As String

            ' -- Save Sub Activity Log --------------------------
            strSANewRowID = CommonFxn.GenerateNewID("POTnASubActDtl")
            strSAQry = " Insert into POTnASubActDtl (pRowID, LocID, POTnAID, SubActDueID, " & _
                " SubActEstimatedDt, SubActActualDt, Remarks, AddonRemarks, SubActNextDueID, " & _
                " recEnable, recDirty, recUser) " & _
                " Values( '" & strSANewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(arrVal(0)) & "', '" & Trim(arrVal(15)) & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(16)))) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(17)))) & ", " & _
                    " '" & Replace(arrVal(19), "'", "''") & "', " & _
                    " '" & Replace(arrVal(20), "'", "''") & "', " & _
                    " '" & Trim(arrVal(18)) & "', 1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strSAQry) < 0 Then
                ErrorCode2Msg("Could not insert the Activity Calendar Sub Activity Log")
                Return False
            End If
            ' ---------------------------------------------------

            ' -- Set Next Sub Activity --------------------------
            If Val(arrVal(18)) = 99 Then    'SubActivityNextAction = 99
                arrVal(15) = ""             'SubActivityID = ""
                arrVal(16) = ""             'SubActEstimatedDt = NullDt
                arrVal(6) = arrVal(17)      'ActualDt = SubActActualDt
            Else
                intAddDays = Val(FrontObject.RetrieveInfo("sysData22", "GenID='46' And Convert(int, MainID) = " & Val(arrVal(2)) & " And SubID = '" & Trim(arrVal(18)) & "'", "Str(NumVal2)"))
                arrVal(15) = arrVal(18)     'SubActivityID = SubActivityNextAction
                arrVal(16) = Convert.ToDateTime(arrVal(17)).AddDays(intAddDays) 'SubActEstimatedDt = SubActActualDt.AddDays(intAddDays)
            End If
            ' ---------------------------------------------------

            Return True
        End Function

        Public Function DeleteLastSubActivity(ByRef arrVal() As String) As Boolean
            Dim strSAQry As String

            ' -- Get Last Activity Log --------------------------
            strSAQry = " Select pRowID, SubActDueID, SubActEstimatedDt " & _
                " From POTnASubActDtl " & _
                " Where POTnAID = '" & Trim(arrVal(0)) & "' " & _
                " Order by recDt Desc, pRowID Desc "
            DataSet = CommonFxn.GetData(strSAQry)
            If DataSet.Tables(0).Rows.Count < 1 Then Return False
            ' ---------------------------------------------------

            ' -- Delete Last Sub Activity -----------------------
            strSAQry = " Delete POTnASubActDtl Where POTnAID = '" & Trim(arrVal(0)) & "' " & _
                " And pRowID = '" & Trim(DataSet.Tables(0).Rows(0).Item("pRowID")) & "' "
            If CommonFxn.ExecuteQuery(strSAQry) < 0 Then
                ErrorCode2Msg("Could not delete the Activity Calendar Sub Activity Log")
                Return False
            End If
            ' ---------------------------------------------------

            ' -- Set Last Sub Activity --------------------------
            arrVal(15) = DataSet.Tables(0).Rows(0).Item("SubActDueID")
            arrVal(16) = DataSet.Tables(0).Rows(0).Item("SubActEstimatedDt")
            arrVal(6) = ""
            ' ---------------------------------------------------

            Return True
        End Function

#End Region
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function Task_Bind(ByVal sBindDate As String, ByVal iTDay As Integer, ByVal iTMonth As Integer, ByVal iTYear As Integer, ByVal User As String) As String
            Dim sArray As String : Dim dtAjax As DataSet : Dim dr_Ajax() As DataRow : Dim BindDate As Date
            CommonFxn = Session("CommonFxn") : sArray = ""

            'Validation-----------------------------------------------By DK
            If sBindDate = "" Then Return ""
            dtAjax = HttpContext.Current.Session("CalendarTask")
            If IsNothing(dtAjax) Then Return ""
            dt_TaskList = dtAjax.Tables(0)

            If dt_TaskList.Rows.Count < 1 Then Return ""
            'Validation-----------------------------------------------By DK




            sArray = ""
            BindDate = CommonFxn.DateCheck.GetStringToDate(sBindDate, intDtFormat)
            'Old After Change Date Problem
            'dr_Ajax = dt_TaskList.Select("Task_Date=" & CommonFxn.DateCheck.GetStr2DateToSave(BindDate, intDtFormat) & " ")
            dr_Ajax = dt_TaskList.Select("TDay=" & iTDay & " And  TMonth=" & Val(iTMonth + 1) & " And TYear=" & iTYear & " ")
            For Row = 0 To dr_Ajax.Length - 1
                If sArray <> "" Then sArray &= "|"
                If Val(dr_Ajax(Row).Item("Task")) > 0 Then sArray &= dr_Ajax(Row).Item("Task_Status") & "~" & dr_Ajax(Row).Item("Task")
            Next

            'If BindDate.Date < System.DateTime.Now.Date Then
            '    dr_Ajax = dt_TaskList.Select("Task_status =3 And Task_Date=" & CommonFxn.DateCheck.GetStr2DateToSave(BindDate, intDtFormat) & " ")
            '    sArray &= "3~" & dr_Ajax.Length
            'ElseIf BindDate.Date > System.DateTime.Now.Date Then
            '    dr_Ajax = dt_TaskList.Select("Task_Status =0 And Task_Date=" & CommonFxn.DateCheck.GetStr2DateToSave(BindDate, intDtFormat) & " ")
            '    sArray &= "0~" & dr_Ajax.Length
            'Else
            '    'Complete
            '    dr_Ajax = dt_TaskList.Select("Task_Status =3 And Task_Date=" & CommonFxn.DateCheck.GetStr2DateToSave(BindDate, intDtFormat) & " ")
            '    If dr_Ajax.Length > 0 Then sArray &= "3~" & dr_Ajax(0).Item("Task")
            '    'Today Assign
            '    dr_Ajax1 = dt_TaskList.Select("Task_Status =0 And Task_Date=" & CommonFxn.DateCheck.GetStr2DateToSave(BindDate, intDtFormat) & " ")
            '    If dr_Ajax1.Length > 0 Then sArray &= "|0~" & dr_Ajax1(0).Item("Task")


            '    'Pending
            '    dr_Ajax2 = dt_TaskList.Select("Task_Status =1 ")
            '    If dr_Ajax2.Length > 0 Then sArray &= "|1~" & dr_Ajax2(0).Item("Task")

            '    'OverDue
            '    dr_Ajax3 = dt_TaskList.Select("Task_Status =2  ")
            '    If dr_Ajax3.Length > 0 Then sArray &= "|2~" & dr_Ajax3(0).Item("Task")
            'End If
            ''Validation-----------------------------------------------By DK




            Return sArray
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function Task_Bind_Data(ByVal startDate As String, ByVal endDate As String, ByVal User As String) As String
            Dim sArray, SqlQuery As String
            sArray = ""
            CommonFxn = Session("CommonFxn")
            SqlQuery = SQUery(0, startDate, endDate, 0, User)
            DataSet = CommonFxn.GetData(SqlQuery)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return ""
            HttpContext.Current.Session("CalendarTask") = DataSet
            Return sArray
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function Task_Bind_DailyData(ByVal startDate As String, ByVal LoadType As Integer, ByVal FilterByTask As String, ByVal FilterType As Integer, ByVal SortBy As Integer, ByVal SortByStatus As String, ByVal User As String) As String
            Dim sArray, SqlQuery, sFilterQuery, sSortQuery, strSubActLogString As String
            Dim intTestValid, intUnreadComment As Integer
            Dim dProdTimeProjections As Double
            Dim dr_Ajax(), drTeam() As DataRow

            sArray = "" : sFilterQuery = "" : sSortQuery = ""

            CommonFxn = Session("CommonFxn")
            POFxn = New POClass(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn)

            ' ===== Load Data ==========================================================================
            If LoadType = 0 Then

                SqlQuery = SQUery(2, startDate, startDate, FilterType, User)

                '--- Load User's Team String ------------------------------------------------
                SqlQuery &= "     " & Chr(253) & "        " & _
                    " Select SubTeamID from UserTeams Where UserID = '" & CommonFxn.User.ID & "' Group by SubTeamID "

                '--- Load PO Team List-------------------------------------------------------
                SqlQuery &= "     " & Chr(253) & "        "
                SqlQuery &= GetPOTeamList()
                ' ---------------------------------------------------------------------------

                DataSet = CommonFxn.GetData(SqlQuery)

                If IsNothing(DataSet) Then Return ""
                Session("CalendarTask") = DataSet
            Else
                DataSet = HttpContext.Current.Session("CalendarTask")
                If IsNothing(DataSet) Then Return ""
            End If
            ' ==============================================================================================


            ' ----- Filter Data ------------------------------------------------
            If FilterType <> -1 Then
                sFilterQuery = "Task_Status=" & FilterType
            End If

            If FilterByTask <> -1 Then
                If sFilterQuery <> "" Then sFilterQuery &= " And "
                sFilterQuery &= "Task_ID=" & FilterByTask
            End If

            sSortQuery = IIf(SortBy = 0, "TaskType ", IIf(SortBy = 1, "Task_Status ", IIf(SortBy = 2, "AssignDate ", IIf(SortBy = 3, "TargetDate ", IIf(SortBy = 4, "TComplete ", "ResponsibleUser ")))))

            dr_Ajax = DataSet.Tables(0).Select(sFilterQuery, sSortQuery & SortByStatus)
            ' ------------------------------------------------------------------


            '--- Build User Team String --------------------------------------------------
            strUserTeam = ""
            For intLoop = 0 To DataSet.Tables(1).Rows.Count - 1
                strUserTeam &= "|" & DataSet.Tables(1).Rows(intLoop).Item("SubTeamID") & "|"
            Next
            '----------------------------------------------------------------------------

            blnViewCommentLog = CommonFxn.GetOption("301016017")
            blnTarget = CommonFxn.GetOption("301016011")
            blnActual = CommonFxn.GetOption("301016012")
            blnActualSys = CommonFxn.GetOption("301016014")

            If dr_Ajax.Length > 0 Then
                For r = 0 To dr_Ajax.Length - 1

                    ' -- Build Team Combo - Responsibilities ------------------------------------
                    strTeamCombo = ""
                    drTeam = DataSet.Tables(2).Select("POID = '" & dr_Ajax(r).Item("Data_RowID1") & "'")
                    For intLoop = 0 To drTeam.Length - 1
                        strTeamCombo &= IIf(Trim(strTeamCombo) = "", "", "|") _
                            & Trim(drTeam(intLoop).Item("TeamName")) & "~" & Trim(drTeam(intLoop).Item("TeamID"))
                    Next
                    strSubMember = ""
                    'dtTemp = dtTnADtl.DefaultView.ToTable(True, "SubTeamMemberID")
                    'For intLoop = 0 To dtTemp.Rows.Count - 1
                    '    If Trim(dtTemp.Rows(intLoop).Item("SubTeamMemberID")) = "" OrElse strSubMember.Contains(Trim(dtTemp.Rows(intLoop).Item("SubTeamMemberID"))) Then Continue For
                    '    strSubMember &= IIf(Trim(strSubMember) <> "", ",", "") & Trim(dtTemp.Rows(intLoop).Item("SubTeamMemberID"))
                    'Next

                    dtPOTeam = FrontObject.FillEnableSubTeamMembers(Trim(dr_Ajax(r).Item("QRTeamID")), "", "[Not Planned]", strSubMember)
                    strTeamMemberCombo = ""
                    For intLoop = 0 To dtPOTeam.Rows.Count - 1
                        strTeamMemberCombo &= IIf(Trim(strTeamMemberCombo) = "", "", "|") _
                            & Trim(dtPOTeam.Rows(intLoop).Item("UserName")) & "~" & Trim(dtPOTeam.Rows(intLoop).Item("pRowID"))
                    Next

                    '----------------------------------------------------------------------------

                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(dr_Ajax(r).Item("POType")) < 50, "21", "31") & "~08")) > 0

                    ' -- User Rights ------------------------------------------------------------
                    blnTargetTemp = False : blnActualTemp = False : blnActualSysTemp = False
                    If Val(dr_Ajax(r).Item("POItemStatus")) <= 20 _
                            And (Val(dr_Ajax(r).Item("POStatus")) = 20 Or Val(dr_Ajax(r).Item("POStatus")) = IIf(IsPOApprovalEnabled, 70, 0)) Then
                        If CommonFxn.User.ContactType < 1 Then blnTargetTemp = blnTarget
                        blnActualTemp = blnActual
                        blnActualSysTemp = blnActualSys
                    End If

                    ' -- Check User Rights ------------------------------------------
                    If CommonFxn.User.ContactType > 0 Then
                        blnIsTeam = Val(dr_Ajax(r).Item("JointResponsibilityID")) = Val(CommonFxn.User.ContactType)
                        blnIsNextSATeam = dr_Ajax(r).Item("SubActivityJointResponsibilityID") = CommonFxn.User.ContactType
                        blnIsLastSATeam = intLastActivityAssoType = CommonFxn.User.ContactType
                    Else
                        blnIsTeam = InStr(strUserTeam, "|" & dr_Ajax(r).Item("SubTeamID") & "|") > 0
                        blnIsNextSATeam = blnIsTeam : blnIsLastSATeam = blnIsTeam
                    End If
                    ' ---------------------------------------------------------------

                    ' -- Check Test Report Status -----------------------------------
                    If Not IsDBNull(dr_Ajax(r).Item("ExtendedDt")) Then
                        intTestValid = CommonFxn.DateCheck.GetDatesDifference(dr_Ajax(r).Item("TestValidUpto"), dr_Ajax(r).Item("ExtendedDt"))
                    ElseIf Not IsDBNull(dr_Ajax(r).Item("DeliveryDt")) Then
                        intTestValid = CommonFxn.DateCheck.GetDatesDifference(dr_Ajax(r).Item("TestValidUpto"), dr_Ajax(r).Item("DeliveryDt"))
                    ElseIf Not IsDBNull(dr_Ajax(r).Item("ConfirmDelDt")) Then
                        intTestValid = CommonFxn.DateCheck.GetDatesDifference(dr_Ajax(r).Item("TestValidUpto"), dr_Ajax(r).Item("ConfirmDelDt"))
                    ElseIf Not IsDBNull(dr_Ajax(r).Item("EndDt")) Then
                        intTestValid = CommonFxn.DateCheck.GetDatesDifference(dr_Ajax(r).Item("TestValidUpto"), dr_Ajax(r).Item("EndDt"))
                    Else : intTestValid = 0
                    End If
                    intTestValid = IIf(intTestValid > 0, -1, IIf(intTestValid < 0, 1, 0))
                    ' ---------------------------------------------------------------

                    ' -- Build Production Projection --------------------------------
                    If dr_Ajax(r).Item("ProdCapacity") > 0 Then
                        dProdTimeProjections = (dr_Ajax(r).Item("SetQty") * dr_Ajax(r).Item("QtySet")) / dr_Ajax(r).Item("ProdCapacity")
                    Else : dProdTimeProjections = 0
                    End If
                    ' ---------------------------------------------------------------

                    ' -- Check Comment Count ----------------------------------------
                    If dr_Ajax(r).Item("CommentCount") > 0 Then
                        intUnreadComment = POFxn.GetCommentStats("41", Trim(dr_Ajax(r).Item("Task_RowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
                    Else : intUnreadComment = 0
                    End If
                    ' ---------------------------------------------------------------

                    '' -- Get Sub Activity Log ---------------------------------------
                    'intLastActivityAssoType = 0
                    strSubActLogString = ""
                    'strSubActLogString = GetSubActLog(dr_Ajax(r).Item("Task_RowID"), intLastActivityAssoType)
                    ' ---------------------------------------------------------------


                    If sArray <> "" Then sArray &= "#"
                    sArray &= Val(dr_Ajax(r).Item("Task_ID")) & "*" '0
                    sArray &= Trim(dr_Ajax(r).Item("Task_RowID")) & "*" '1
                    sArray &= Trim(dr_Ajax(r).Item("TaskType")) & "*" '2
                    sArray &= Trim(dr_Ajax(r).Item("Task_Title")) & "*" '3
                    sArray &= Trim(dr_Ajax(r).Item("Task_Title2")) & "*" '4
                    sArray &= CommonFxn.DateCheck.DateToString(dr_Ajax(r).Item("AssignDate")) & "*" '5
                    sArray &= CommonFxn.DateCheck.DateToString(dr_Ajax(r).Item("TargetDate")) & "*" '6
                    sArray &= CommonFxn.DateCheck.DateToString(dr_Ajax(r).Item("TComplete")) & "*" '7 dActualDt
                    sArray &= Trim(dr_Ajax(r).Item("ResponsibleUser")) & "*" '8
                    sArray &= IIf(Val(dr_Ajax(r).Item("Task_Status")) = 0, "Assign", IIf(Val(dr_Ajax(r).Item("Task_Status")) = 1, "Pending", IIf(Val(dr_Ajax(r).Item("Task_Status")) = 2, "Due", IIf(Val(dr_Ajax(r).Item("Task_Status")) = 3, "Completed", "OverDue")))) & "*" '9
                    sArray &= Val(dr_Ajax(r).Item("Task_Status")) & "*" '10
                    sArray &= Trim(dr_Ajax(r).Item("Task_Descr1")) & "*" '11 Temp PO Number
                    sArray &= Trim(dr_Ajax(r).Item("Task_Descr2")) & "*" '12 Buyer PO Number
                    sArray &= Trim(dr_Ajax(r).Item("Task_Descr3")) & "*" '13
                    sArray &= Trim(dr_Ajax(r).Item("Data_RowID1")) & "*" '14  PO Row ID
                    sArray &= Trim(dr_Ajax(r).Item("Data_RowID2")) & "*" '15 POItemHdrID Row ID
                    sArray &= Trim(dr_Ajax(r).Item("Data_RowID3")) & "*" '16 TaskCalendar_POItemDtlRowID
                    sArray &= Val(dr_Ajax(r).Item("JointResponsibilityID")) & "*" '17 JointResponsibilityID
                    sArray &= Val(dr_Ajax(r).Item("ActivityType")) & "*" '18 iActivityType
                    sArray &= IIf(dr_Ajax(r).Item("IsTnAOwner") > 0 And CommonFxn.User.ContactType < 1, 1, 0) & "*" '19 IsTnAOwner
                    sArray &= CommonFxn.User.ContactType & "*"      '20 User Type
                    sArray &= strTeamCombo & "*"                    '21 Responsibility Array String
                    sArray &= Trim(dr_Ajax(r).Item("SubTeamID")) & "*" '22 SubTeamID
                    sArray &= dr_Ajax(r).Item("ActivityID") & "*"   '23 ActivityID
                    sArray &= IIf(blnTargetTemp, 1, 0) & "*"        '24 blnTarget, iCanTarget
                    sArray &= IIf(blnActualTemp, 1, 0) & "*"        '25 blnActual, iCanActual
                    sArray &= IIf(blnIsTeam, 1, 0) & "*"            '26 blnIsTeam, iMyActivity
                    sArray &= CommonFxn.DateCheck.DateToString(dr_Ajax(r).Item("PlanDt")) & "*" '27 dPlanDt
                    sArray &= Trim(dr_Ajax(r).Item("PlanIsHoliday")) & "*" '28 sPlanIsHoliday
                    sArray &= Trim(dr_Ajax(r).Item("CheckListCount")) & "*" '29 iCheckListCount
                    sArray &= Trim(dr_Ajax(r).Item("SubTeamMemberID")) & "*" '30 sSubTeamMemberID
                    sArray &= strTeamMemberCombo & "*"              '31 strTeamMemberCombo
                    sArray &= IIf(intTestValid < 0, 0, 1) & "*"     '32 iTestValid
                    sArray &= CommonFxn.DateCheck.DateToString(dr_Ajax(r).Item("TestValidUpto")) & "*" '33 dTestValidUpto
                    sArray &= Trim(dr_Ajax(r).Item("POType")) & "*" '34 TnACalendar_POTypeID
                    sArray &= Format(dr_Ajax(r).Item("ProdQty"), "##0.##") & "*" '35 dProdQty
                    sArray &= Format(dProdTimeProjections, "##0.##") & "*" '36 dProdTimeProjections
                    sArray &= Format(dr_Ajax(r).Item("ReqdQty"), "##0.##") & "*" '37 dReqdQty
                    sArray &= FrontObject.FixJSText(dr_Ajax(r).Item("UnitDs")) & "*" '38 sUnitDs
                    sArray &= FrontObject.FixJSText(dr_Ajax(r).Item("MaterialDescr")) & "*" '39 sMaterialDescr
                    sArray &= Format(dr_Ajax(r).Item("ProdCapacity"), "##0.##") & "*" '40 dProdCapacity
                    sArray &= Val(dr_Ajax(r).Item("AssoMachineCount")) & "*" '41 iAssoMachineCount
                    sArray &= FrontObject.FixJSText(Replace(dr_Ajax(r).Item("ActivityHistory"), Chr(7), "|")) & "*" '42 sActivityHistory
                    sArray &= FrontObject.FixJSText(Trim(dr_Ajax(r).Item("Remarks"))) & "*" '43 sRemarks
                    sArray &= Val(dr_Ajax(r).Item("MachineQty")) & "*" '44 iMachineQty
                    sArray &= Val(dr_Ajax(r).Item("CommentCount")) & "*" '45 iCommentCount
                    sArray &= Val(intUnreadComment) & "*" '46 iUnreadComment
                    sArray &= Val(dr_Ajax(r).Item("EnclCount")) & "*" '47 iEnclCount
                    sArray &= Trim(dr_Ajax(r).Item("MaterialID")) & "*" '48 sMaterialID
                    sArray &= Trim(dr_Ajax(r).Item("ItemType")) & "*" '49 TnACalendar_POTypeID
                    sArray &= IIf(blnActualSysTemp, 1, 0) & "*" '50 TaskCalendar_CanActualSys
                    sArray &= CommonFxn.DateCheck.DateToString(dr_Ajax(r).Item("StartActualDt")) & "*" '51 dStartActualDt
                    sArray &= "0" & "*" '52 iResubmit
                    sArray &= FrontObject.FixJSText(dr_Ajax(r).Item("SubActivityActionString") & "|Pending~0") & "*" '53 sSubActivityActionString
                    sArray &= IIf(blnIsNextSATeam, 1, 0) & "*" '54 iCanNextSubAct
                    sArray &= FrontObject.FixJSText(Trim(dr_Ajax(r).Item("SubActivityDescr"))) & "*" '55 sSubActivityDescr
                    sArray &= CommonFxn.DateCheck.DateToString(dr_Ajax(r).Item("SubActEstimatedDt")) & "*" '56 dSubActEstimatedDt
                    sArray &= Trim(dr_Ajax(r).Item("SubActivityNextAction")) & "*" '57 sSubActivityNextAction
                    sArray &= FrontObject.FixJSText(Trim(dr_Ajax(r).Item("SubActivityNextActionRemarks"))) & "*" '58 sSubActivityNextActionRemarks
                    sArray &= FrontObject.FixJSText(strSubActLogString) & "*" '59 sSubActLogString
                    sArray &= IIf(blnIsLastSATeam, 1, 0) & "*" '60 iCanLastSubAct
                    sArray &= Val(dr_Ajax(r).Item("SubActivityDeleteLastAction")) & "*" '61 iSubActivityDeleteLastAction
                    sArray &= CommonFxn.DateCheck.DateToString(dr_Ajax(r).Item("SubActActualDt")) & "*" '62 dSubActActualDt
                    sArray &= Trim(dr_Ajax(r).Item("SubActivityID")) & "*" '63 sSubActivityID
                    sArray &= FrontObject.FixJSText(Trim(dr_Ajax(r).Item("SubActivityNextActionDs"))) & "*" '64 sSubActivityNextActionDs
                    sArray &= Val(dr_Ajax(r).Item("IsCommonActivity")) & "*" '65 iCommonActivity

                Next
            End If

            ' ----- Build Joint Responsibility Array ---------------------------
            strAssoCombo = "Employee~0"
            If CommonFxn.ApplicationValues.Item("NoOfCustomers") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Customer~1"
            End If
            If CommonFxn.ApplicationValues.Item("NoOfVendors") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Vendor~2"
            End If
            If CommonFxn.ApplicationValues.Item("NoOfLiasionAgencies") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Agencies~21"
            End If
            ' ------------------------------------------------------------------

            Return sArray & "!" & strAssoCombo & "!" & IIf(blnViewCommentLog, 1, 0) & "!" & startDate
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CheckIfHoliday(ByVal strDate As String, ByVal intDirection As Integer) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            Return FrontObject.IsHoliday(strDate, 0)
        End Function

        Private Function GetSubActLog(ByVal strPOTnAID As String, ByRef intLastActivityAssoType As Int16) As String
            Dim intSALoop As Integer
            Dim strSQL, strSubActLog As String
            Dim dsTemp As DataSet

            ' -- Get Data ---------------------------------------------------
            strSQL = " Select sa.pRowID As SubActRowID, sa.SubActDueID As SubActivityID, " & _
                " ISNULL(uAct.SubDescr,sAct.SubDescr) As SubActivityDescr, ISNULL(uAct.Priviledge,sAct.Priviledge) As AssoTypeID, " & _
                " sa.SubActEstimatedDt, sa.SubActActualDt, sa.Remarks, sa.AddonRemarks, sa.SubActNextDueID, " & _
                " sa.recUser, ISNULL(um.UserName,'') as recUserName, " & _
                " Convert(int,ISNULL(uAsso.AssociateTypeID,'0')) As recUserType, sa.recDt, sAct.Form " & _
                " From POTnASubActDtl sa " & _
                " Inner Join POTnA on POTnA.pRowID = sa.POTnAID " & _
                " Inner Join GenMst gdAct on gdAct.GenID='045' And gdAct.pGenRowID = POTnA.ActivityID " & _
                " Inner Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gdAct.numVal3 And sAct.SubID = sa.SubActDueID " & _
                " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
                " Left Join userMaster um On um.pUserID = sa.recUser " & _
                " Left Join AssoHeader uAsso on uAsso.pRowID = um.fContactID " & _
                " Where sa.POTnAID = '" & Trim(strPOTnAID) & "' "
            If CommonFxn.User.ContactType = 1 Then
                strSQL &= " And (gdAct.numVal5 < 1 Or ISNUMERIC(sAct.Form) = 0 Or Convert(int,sAct.Form) in (1,3) ) "
            ElseIf CommonFxn.User.ContactType = 2 Then
                strSQL &= " And (gdAct.numVal5 < 1 Or ISNUMERIC(sAct.Form) = 0 Or Convert(int,sAct.Form) in (2,3) ) "
            End If
            strSQL &= " Order by sa.recDt Desc, sa.pRowID Desc "
            dsTemp = CommonFxn.GetData(strSQL)
            If dsTemp.Tables(0).Rows.Count < 1 Then Return ""
            intLastActivityAssoType = dsTemp.Tables(0).Rows(0).Item("AssoTypeID")
            ' ---------------------------------------------------------------

            ' -- Build Text String ------------------------------------------
            strSubActLog = ""
            For intSALoop = 0 To dsTemp.Tables(0).Rows.Count - 1
                strSubActLog &= IIf(Trim(strSubActLog) = "", "", "|") _
                    & dsTemp.Tables(0).Rows(intSALoop).Item("SubActRowID") _
                    & "~" & Replace(dsTemp.Tables(0).Rows(intSALoop).Item("SubActivityDescr"), "'", "&#39;") _
                    & "~" & dsTemp.Tables(0).Rows(intSALoop).Item("SubActivityID") _
                    & "~" & CommonFxn.DateCheck.DateToString(dsTemp.Tables(0).Rows(intSALoop).Item("SubActEstimatedDt")) _
                    & "~" & CommonFxn.DateCheck.DateToString(dsTemp.Tables(0).Rows(intSALoop).Item("SubActActualDt")) _
                    & "~"
                'If CommonFxn.User.ContactType <> 2 Or dsTemp.Tables(0).Rows(intSALoop).Item("recUserType") <> 1 Then
                '    '    If CommonFxn.User.ContactType <> 2 Or Val(Mid(dsTemp.Tables(0).Rows(intSALoop).Item("SubActNextDueID"), 2, 1)) <> 7 Then
                strSubActLog &= Replace(dsTemp.Tables(0).Rows(intSALoop).Item("Remarks"), "'", "&#39;")
                'End If
                strSubActLog &= "~" & Replace(dsTemp.Tables(0).Rows(intSALoop).Item("recUserName"), "'", "&#39;") _
                    & "~" & CommonFxn.DateCheck.DateToString(dsTemp.Tables(0).Rows(intSALoop).Item("recDt")) _
                    & "~" & Replace(dsTemp.Tables(0).Rows(intSALoop).Item("AddonRemarks"), "'", "&#39;")
            Next
            ' ---------------------------------------------------------------

            Return strSubActLog
        End Function

        Public Function GetPOTeamList() As String
            Dim strQry As String

            ' -- Load Data ---------------------------------------------------------------
            strQry = " Select sys.SubID As TeamTypeID, ISNULL(ur.SubDescr,sys.SubDescr) As TeamTypeDs, " & _
                " POTeam.TeamID, TeamName = st.UserName + ' (' + ISNULL(ur.SubDescr, (CASE WHEN ISNULL(sys.Form,'') <> '' THEN ISNULL(sys.Form,'') ELSE sys.SubDescr END)) + ')' " & _
                " ,POTeam.POID " & _
                " From SysData22 sys " & _
                " Inner Join POTeam on POTeam.TeamType = sys.SubID " & _
                " Inner Join SubTeamHeader st on st.UserType = POTeam.TeamType And st.pRowID = POTeam.TeamID " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Where sys.GenID='35' And sys.MainID='00' And sys.Priviledge = 1 " & _
                "       And ISNULL(ur.numVal1,sys.numVal1)=1 And ISNULL(ur.numVal2,sys.numVal2)=1 " & _
                " Order by TeamTypeID, TeamName "
            ' ----------------------------------------------------------------------------
            Return strQry

        End Function
#End Region

#Region "SQL Query"
        Public Function SQUery(ByVal Type As Integer, ByVal sDate As String, ByVal eDate As String, Optional ByVal iReportSelect As Integer = 0, Optional ByVal user As String = "-1") As String
            Dim Query, sValue As String : Dim startDate, endDate As Date
            startDate = CommonFxn.DateCheck.GetStringToDate(sDate, intDtFormat)
            endDate = CommonFxn.DateCheck.GetStringToDate(eDate, intDtFormat)
            arrParamString = Session("AdvanceSearchArray")

            If Type = 2 Then
                Query = "WITH ROW_TABLE AS ( "
                Query &= "Select TNA.Task_ID,TNA.TaskType,TNA.Task_RowID,TNA.AssignDate,TNA.TargetDate,TNA.TComplete,TNA.Task_Status,TNA.Task_Date, "
                Query &= "ISNULL(gd.MainDescr,'['+ISNULL(sys.MainDescr,'')+']') As Task_Title,(Isnull(SubTeamHeader.UserName,'')+'('+SubTeamHeader.TeamTypeAbbrv+')') As ResponsibleUser, "


                ' ----- Added for - Remarks, Responsibility, Joint, Actual Date, Comment, Enclosures columns -----
                Query &= " POTnA.JointResponsibilityID, ISNULL(gd.numVal3,0) As ActivityType, TNA.UserID As SubTeamID, TNA.Other2 As ActivityID, "
                Query &= " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, "
                Query &= " Convert(int,PoHdr.Status) As POStatus, ItemHdr.Status As POItemStatus, PoHdr.POType,"
                Query &= " ISNULL(uAct.Priviledge,ISNULL(sAct.Priviledge,0)) As SubActivityJointResponsibilityID, POTnA.PlanDt, dbo.IsHoliday(PoTnA.PlanDt) As PlanIsHoliday, "
                Query &= " CheckListCount = ISNULL((Select Count(pRowID) From GenSizeGroupMst gdChk Where gdChk.GenRowID = POTnA.ActivityID),0), "
                Query &= " ISNULL(POTnA.SubTeamMemberID,'') As SubTeamMemberID, ISNULL(POHdr.QRID,'') As QRTeamID, ItemHdr.ExtendedDt, ItemHdr.DeliveryDt, "
                Query &= " TestValidUpto = (Case When ISNULL(gd.numVal3,0) in (1,7) " & _
                                "                       Then (Select Max(ValidUpto) From POTnATesting TR1 " & _
                                "                                       Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                                "                                       Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                                "                                       Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                                "                                       Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                                "                                       Where PO1.CustomerID = POHdr.CustomerID " & _
                                " " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                                "                                           And TR1.TestStatus <> 1 " & _
                                "                                           And Dtl1.ItemID = ItemDtl.ItemID " & _
                                "                                           And PoTnA1.ActivityID = PoTnA.ActivityID) " & _
                                "                       Else Convert(datetime,null) End), "
                Query &= " ItemHdr.ConfirmDelDt, ItemDtl.EndDt, ISNULL(POTnA.ProdQty, 0) As ProdQty, ISNULL(POTnA.ProdCapacity, 0) As ProdCapacity, ItemHdr.Qty As SetQty, "
                Query &= " ItemDtl.QtySet, ISNULL(POTnA.ReqdQty, 0) As ReqdQty, "
                Query &= " UnitDs = (Case When ISNULL(gdUnit.Abbrv,'') <> '' Then ISNULL(gdUnit.Abbrv,'') Else ISNULL(gdUnit.MainDescr,'') End),"
                Query &= " ISNULL(POTnA.MaterialID,'') As MaterialID, " & _
                                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(POTnA.AddOnInfo,'') <> '' Then ' [' Else '' End) " & _
                                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Then ISNULL(mm.ItemDescr,'') Else '' End)  " & _
                                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' AND ISNULL(POTnA.AddOnInfo,'') <> '' Then ' - ' Else '' End) " & _
                                "      + (Case When ISNULL(POTnA.AddOnInfo,'') <> '' Then ISNULL(POTnA.AddOnInfo,'') Else '' End)  " & _
                                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(POTnA.AddOnInfo,'') <> '' Then ']' Else '' End)  As MaterialDescr, "
                Query &= " MachineQty = ISNULL(POTnA.MachineQty, 0), "
                Query &= " AssoMachineCount = ISNULL((SELECT COUNT(ami.pRowID) From AssoMachineInfo ami WHERE ami.AssoID = POHdr.VendorID AND ami.ActivityID = POTnA.ActivityID),0), "
                Query &= " dbo.GetActivityHistory(POHdr.CustomerID, ItemDtl.ItemID, POTnA.ActivityID, POTnA.ItemType, POTnA.MaterialID, POTnA.pRowID) As ActivityHistory, "
                Query &= " PoTnA.Remarks, CommentCount = ISNULL((Select Count(pRowID) From Comment Where ContextID = POTnA.pRowID And ContextType = '41'),0), "
                Query &= " 0 As CommentLog, EnclCount = ISNULL((Select Count(*) from Enclosures e1 Where e1.ContextType = '41' And e1.ContextID = POTnA.pRowID),0), "
                Query &= " ISNULL(TNA.Other4,'') ItemType, PoTnA.StartActualDt, "
                Query &= " SubActivityActionString = (Case When ISNULL(gd.numVal5,0) > 0 And ISNULL(sAct.MoreInfo,'') <> '' Then ISNULL(sAct.MoreInfo,'') Else ISNULL(sAct.AddOnInfo,'') End), "
                Query &= " ISNULL(sAct.SubID,'') As SubActivityID, ISNULL(uAct.SubDescr,ISNULL(sAct.SubDescr,'')) As SubActivityDescr, POTnA.SubActEstimatedDt, "
                Query &= " Convert(char(2),'0') As SubActivityNextAction, Convert(varchar(50),'') As SubActivityNextActionDs, "
                Query &= " Convert(varchar(100),'') As SubActivityNextActionRemarks, 0 As SubActivityDeleteLastAction, Convert(datetime, null) As SubActActualDt,"
                Query &= " ISNULL(gd.numVal7, 0) As IsCommonActivity, "
                '-------------------------------------------------------------------------------------------------



                Query &= "(Case When Convert(int,ISNULL(TNA.Other4,0)) >0 Then (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(TNA.Other5,'') <> '' Then ' [' Else '' End)+ (Case When ISNULL(mm.ItemDescr,'') <> '' Then ISNULL(mm.ItemDescr,'') Else '' End) "
                Query &= "+ (Case When ISNULL(mm.ItemDescr,'') <> '' AND ISNULL(TNA.Other5,'') <> '' Then ' - ' Else '' End)       + (Case When ISNULL(TNA.Other5,'') <> '' Then ISNULL(TNA.Other5,'') Else '' End)        + (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(TNA.Other5,'') <> '' Then ']' Else '' End) "
                Query &= " Else '' end) As Task_Title2, "
                Query &= " Isnull(PoHdr.IIPONo,'') As Task_Descr1,Isnull(PoHdr.BuyerPONo,'') As Task_Descr2,Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') as Task_Descr3, "
                Query &= " PoHdr.pRowID As Data_RowID1,ItemHdr.pRowID As Data_RowID2,ItemDtl.pRowID As Data_RowID3 "


                Query &= "from [Calendar_Data] TNA "

                Query &= "Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = TNA.Other2 "
                Query &= "Left Join sysData22 sys on sys.GenID = '03' And sys.MainID = Isnull(TNA.Other4 ,0) And TNA.Task_ID=0  "
                Query &= "Left Join POITemDtl ItemDtl on ItemDtl.pRowID= TNA.Other3 "
                Query &= "Left Join POITEMHdr ItemHdr on ItemHdr.pRowID= ItemDtl.POITEMHdrID "
                Query &= "Left Join POHdr PoHdr on PoHdr.pRowID= ItemHdr.POID "
                Query &= "Left Join vwMaterialMst mm On mm.pRowID = TNA.Other1  "
                Query &= "Left Join ItemMst Item On Item.pRowID = ItemDtl.ItemID "
                Query &= "Left Join SubTeamHeader  on SubTeamHeader.pRowID=TNA.UserID "

                Query &= " Left Join GenMst gdUnit on gdUnit.pGenRowID = mm.PurchUnitID "
                Query &= " Left Join POTnA On POTnA.pRowID = TNA.Task_RowID "
                Query &= " Left Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gd.numVal3 And sAct.SubID = POTnA.SubActDueID "
                Query &= " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID "

                Query &= "Where TNA.Task_ID=0 "

                'Query &= "And TNA.UserID in (Select sd.SubTeamHdrID From SubTeamDtl sd  where sd.SubTeamHdrID =     TNA.UserID And sd.UserID = '" & CommonFxn.User.ID & "') "

                Query &= " And TNA.UserID "
                If Trim(user) = "-1" Then ' All
                    Query &= "in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = TNA.UserID And sd.UserID = '" & CommonFxn.User.ID & "') "
                ElseIf Trim(user) = "0" Then ' My Task
                    Query &= "in (Select pRowID From SubTeamHeader where HeadUserID = '" & CommonFxn.User.ID & "') "
                Else : Query &= "= '" & user & "' " ' Team Head
                End If


                'Advance Search------------------------------------
                If Trim(arrParamString(23)) <> "" Then
                    Query &= " And PoHdr.CompanyID='" & Trim(arrParamString(23)) & "' "
                End If

                If Trim(arrParamString(24)) <> "" And Trim(arrParamString(24)) <> "0" Then
                    sValue = IIf(Val(arrParamString(24)) = 1, "TNA.AssignDate", IIf(Val(arrParamString(24)) = 2, "TNA.TargetDate", "TNA.TComplete"))
                    Query &= " And Convert(DateTime,dbo.[CDate](" & sValue & "),103) Between Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(2))) & "',103) And Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(3))) & "',103)"
                End If

                If Trim(arrParamString(82)) <> "" Then
                    Query &= "( (TNA.UserID in (" & Trim(arrParamString(82)) & ") And Task_ID=0) )"
                End If

                If Trim(arrParamString(47)) <> "" Then

                    Query &= " And (PoHdr.pRowID like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' "
                    Query &= " Or PoHdr.IIPONo like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                    Query &= "  Or PoHdr.BuyerPONo like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                    Query &= "  Or Item.ItemNo like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                    Query &= "  Or gd.MainDescr like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                    Query &= ")"
                End If
                'Advance Search------------------------------------

                Query &= " Union "



                Query &= "Select "
                Query &= "TODO.Task_ID,TODO.TaskType,TODO.Task_RowID,TODO.AssignDate,TODO.TargetDate,TODO.TComplete,TODO.Task_Status,TODO.Task_Date,TODO.Other2 As Task_Title, "
                Query &= "UM.UserName As ResponsibleUser, "




                Query &= " 99 As JointResponsibilityID, 0 As ActivityType, '' As SubTeamID, '' As ActivityID, 0 As IsTnAOwner, "
                Query &= " 0 As POStatus, '' As POItemStatus, 0 As POType, 0 As SubActivityJointResponsibilityID, getDate() As PlanDt, '' As PlanIsHoliday,"
                Query &= " 0 As CheckListCount, '' As SubTeamMemberID, '' As QRTeamID, ExtendedDt = Convert(datetime,null), DeliveryDt = Convert(datetime,null), "
                Query &= " TestValidUpto = Convert(datetime,null), ConfirmDelDt = Convert(datetime,null), EndDt = Convert(datetime,null), 0 As ProdQty, 0 As ProdCapacity, "
                Query &= " 0 As SetQty, 0 As QtySet, 0 As ReqdQty, '' As UnitDs, '' As MaterialID, '' As MaterialDescr, "
                Query &= " 0 As  MachineQty, 0 As AssoMachineCount, '' As ActivityHistory, '' As Remarks, 0 As CommentCount, 0 As CommentLog, 0 As EnclCount, '' As ItemType,"
                Query &= " Convert(Datetime,null) As StartActualDt, '' As SubActivityActionString, '' As SubActivityID, '' As SubActivityDescr, "
                Query &= " Convert(Datetime,null) As SubActEstimatedDt, Convert(char(2),'0') As SubActivityNextAction, Convert(varchar(50),'') As SubActivityNextActionDs, "
                Query &= " '' As SubActivityNextActionRemarks, 0 As SubActivityDeleteLastAction, Convert(datetime, null) As SubActActualDt, "
                Query &= " 0 As IsCommonActivity, "




                Query &= "'' As Task_Title2,   "
                Query &= "TODO.Other1 As Task_Descr1,Isnull(Category.MainDescr,'') As Task_Descr2,'' As Task_Descr3, "
                Query &= " '' As Data_RowID1,'' As Data_RowID2,TODO.Other3 As Data_RowID3 "

                Query &= "from [Calendar_Data] TODO "
                Query &= "Left Join UserMaster UM on UM.pUserID = TODO.UserID "
                Query &= "Left Join GenMst Category on Category.GenID = '048' And Category.pGenRowID = TODO.Other5 "
                Query &= "Where Task_ID=1 "
                Query &= " And "

                If Trim(user) = "-1" Then ' All
                    Query &= "  (TODO.UserID = '" & CommonFxn.User.ID & "' And TODO.UserID in  "
                    Query &= " (Select tbl.UserID From (  Select td.UserID from TeamHdr th  Inner join TeamDtl td on td.TeamHdrID = th.pRowID   "
                    Query &= " Inner join SubTeamDtl sd on sd.SubTeamHdrID = td.SubTeamID Where th.CoUserID = '" & CommonFxn.User.ID & "'    UNION  Select d2.UserID From SubTeamDtl d1  "
                    Query &= " Inner join SubTeamHeader h on h.pRowID = d1.SubTeamHdrID   Inner join SubTeamDetail d2 on d2.SubTeamHdrID = h.pRowID  Where d1.UserID = '" & CommonFxn.User.ID & "'  ) "
                    Query &= " tbl Group by tbl.UserID ) )  "
                ElseIf Trim(user) = "0" Then ' My Task
                    Query &= " TODO.UserID = '" & CommonFxn.User.ID & "'"
                Else : Query &= " TODO.UserID = '" & user & "'"
                End If

                'Advance Search------------------------------------
                If Trim(arrParamString(47)) <> "" Then
                    Query &= "And ( (TODO.Other2 like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' And Task_ID=1)  "
                    Query &= "  Or (TODO.Other1 like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' And Task_ID=1)  "
                    Query &= ")"
                End If

                If Trim(arrParamString(24)) <> "" And Trim(arrParamString(24)) <> "0" Then
                    sValue = IIf(Val(arrParamString(24)) = 1, "TODO.AssignDate", IIf(Val(arrParamString(24)) = 2, "TODO.TargetDate", "TODO.TComplete"))
                    strQry &= " And Convert(DateTime,dbo.[CDate](" & sValue & "),103) Between Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(2))) & "',103) And Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(3))) & "',103)"
                End If

                If Trim(arrParamString(83)) <> "" Then
                    Query &= "( (TODO.UserID in (" & Trim(arrParamString(83)) & ") And TODO.Task_ID=1) )"
                End If
                'Advance Search------------------------------------


                Query &= " ) "

                If iReportSelect = 5 Then
                    Query &= "Select Top 100  *  from ROW_TABLE Where Task_Status=5 "
                    If Trim(arrParamString(25)) <> "" And Trim(arrParamString(25)) <> "-1" Then
                        Query &= " Task_ID=" & Trim(arrParamString(25))
                    End If
                    Query &= "  Order By TaskType,Task_Date  "
                Else
                    Query &= "Select  *  from ROW_TABLE Where Task_Status<>5  And  Convert(DateTime,Task_Date,103)=  Convert(DateTime,'" & sDate & "',103)  "
                    If Trim(arrParamString(25)) <> "" And Trim(arrParamString(25)) <> "-1" Then
                        Query &= " Task_ID=" & Trim(arrParamString(25))
                        Query &= " And "
                    End If
                    Query &= "   Order By TaskType,Task_Date "
                End If


            Else


                Query = "WITH ROW_TABLE AS ( "
                Query &= "Select TNA.* from [Calendar_Data] TNA  "

                Query &= " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = TNA.Other2 "
                Query &= " Left Join POItemDtl PODtl on PODtl.pRowID=Isnull(TNA.Other3,'')  "
                Query &= " Left Join POItemHdr on POItemHdr.pRowID=Isnull(PODtl.POItemHdrID,'')  "
                Query &= " Left Join POHdr PO on PO.pRowID=Isnull(POItemHdr.POID,'')   "
                Query &= " Left Join ItemMst Item On Item.pRowID = PODtl.ItemID "

                Query &= " Where Task_ID=0 "
                'Query &= "And TNA.UserID in (Select sd.SubTeamHdrID From SubTeamDtl sd  where sd.SubTeamHdrID =     TNA.UserID And sd.UserID = '" & CommonFxn.User.ID & "') "

                Query &= " And TNA.UserID "
                If Trim(user) = "-1" Then ' All
                    Query &= "in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = TNA.UserID And sd.UserID = '" & CommonFxn.User.ID & "') "
                ElseIf Trim(user) = "0" Then ' My Task
                    Query &= "in (Select pRowID From SubTeamHeader where HeadUserID = '" & CommonFxn.User.ID & "') "
                Else : Query &= "= '" & user & "' " ' Team Head
                End If

                'Advance Search------------------------------------
                If Trim(arrParamString(23)) <> "" Then
                    Query &= " And PO.CompanyID='" & Trim(arrParamString(23)) & "' "
                End If

                If Trim(arrParamString(47)) <> "" Then

                    Query &= " And (PO.pRowID like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' "
                    Query &= " Or PO.IIPONo like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                    Query &= "  Or PO.BuyerPONo like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                    Query &= "  Or Item.ItemNo like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                    Query &= "  Or gd.MainDescr like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "

                    Query &= ")"
                End If

                If Trim(arrParamString(24)) <> "" And Trim(arrParamString(24)) <> "0" Then
                    sValue = IIf(Val(arrParamString(24)) = 1, "TNA.AssignDate", IIf(Val(arrParamString(24)) = 2, "TNA.TargetDate", "TNA.TComplete"))
                    Query &= " And Convert(DateTime,dbo.[CDate](" & sValue & "),103) Between Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(2))) & "',103) And Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(3))) & "',103)"
                End If



                If Trim(arrParamString(82)) <> "" Then
                    Query &= "( (TNA.UserID in (" & Trim(arrParamString(82)) & ") And Task_ID=0) )"
                End If

                'Advance Search------------------------------------


                Query &= " Union "


                Query &= "Select * from [Calendar_Data] TODO Where Task_ID=1 And "


                If Trim(user) = "-1" Then ' All
                    Query &= "  (TODO.UserID = '" & CommonFxn.User.ID & "' And TODO.UserID in  "
                    Query &= " (Select tbl.UserID From (  Select td.UserID from TeamHdr th  Inner join TeamDtl td on td.TeamHdrID = th.pRowID   "
                    Query &= " Inner join SubTeamDtl sd on sd.SubTeamHdrID = td.SubTeamID Where th.CoUserID = '" & CommonFxn.User.ID & "'    UNION  Select d2.UserID From SubTeamDtl d1  "
                    Query &= " Inner join SubTeamHeader h on h.pRowID = d1.SubTeamHdrID   Inner join SubTeamDetail d2 on d2.SubTeamHdrID = h.pRowID  Where d1.UserID = '" & CommonFxn.User.ID & "'  ) "
                    Query &= " tbl Group by tbl.UserID ) )  "
                ElseIf Trim(user) = "0" Then ' My Task
                    Query &= " TODO.UserID = '" & CommonFxn.User.ID & "'"
                Else : Query &= " TODO.UserID = '" & user & "'"
                End If

                'Advance Search------------------------------------
                If Trim(arrParamString(47)) <> "" Then
                    Query &= "And ( (TODO.Other2 like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' And Task_ID=1)  "
                    Query &= "  Or (TODO.Other1 like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' And Task_ID=1)  "
                    Query &= ")"
                End If

                If Trim(arrParamString(24)) <> "" And Trim(arrParamString(24)) <> "0" Then
                    sValue = IIf(Val(arrParamString(24)) = 1, "TODO.AssignDate", IIf(Val(arrParamString(24)) = 2, "TODO.TargetDate", "TODO.TComplete"))
                    strQry &= " And Convert(DateTime,dbo.[CDate](" & sValue & "),103) Between Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(2))) & "',103) And Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(3))) & "',103)"
                End If


                If Trim(arrParamString(83)) <> "" Then
                    Query &= "( (TODO.UserID in (" & Trim(arrParamString(83)) & ") And Task_ID=1) )"
                End If

                'Advance Search------------------------------------

                Query &= " ) "
                Query &= " Select Task_status,Task_Date,Count(*) As Task,Day(Task_Date) As TDay,Month(Task_Date) As TMonth,Year(Task_Date) As TYear from ROW_TABLE "
                Query &= " Where "
                If Trim(arrParamString(25)) <> "" And Trim(arrParamString(25)) <> "-1" Then
                    Query &= " Task_ID=" & Trim(arrParamString(25))
                    Query &= " And "
                End If

                Query &= "  Task_Status<>5 And ( Convert(DateTime,Task_Date,103) >= Convert(DateTime,'" & sDate & "',103) And Convert(DateTime,Task_Date,103) <= Convert(DateTime,'" & eDate & "',103) ) "
                Query &= " Group By Task_status,Task_Date "

            End If


            Return Query
        End Function
#End Region

#Region " Load Data "
        Private Function LoadDataTables(ByVal User As String) As Boolean

            Load_OverDue_Pending(User)

            ' ----- Load Team Combo --------------------------------------------
            strQry = " SELECT pRowID As ReturnValues, Team = UserName + ' (' + TeamTypeDescr + ')' From SubTeamHeader" & _
                   " Where pRowID in (Select SubTeamHdrID From SubTeamDtl where userID = '" & CommonFxn.User.ID & "')"
            DataSet = CommonFxn.GetData(strQry)
            ' ------------------------------------------------------------------


            Return True
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function Load_OverDue_Pending(ByVal User As String) As String
            Dim sValue As String
            sValue = ""
            CommonFxn = Session("CommonFxn")
            arrParamString = Session("AdvanceSearchArray")

            strQry = " Select Sum(Task) As Task From ( Select Count(*) As Task, Task_Status from [Calendar_Data] Cal "
            strQry &= " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = Cal.Other2 And Cal.Task_ID=0 "
            strQry &= " Left Join POItemDtl PODtl on PODtl.pRowID=Isnull(Cal.Other3,'') "
            strQry &= " Left Join POItemHdr on POItemHdr.pRowID=Isnull(PODtl.POItemHdrID,'') "
            strQry &= " Left Join POHdr PO on PO.pRowID=Isnull(POItemHdr.POID,'') "
            strQry &= " Left Join ItemMst Item On Item.pRowID = PODtl.ItemID "

            strQry &= " Where Cal.Task_Status in(1,5) "

            strQry &= " And Cal.UserID "
            If Trim(User) = "-1" Then ' All
                strQry &= "in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = Cal.UserID And sd.UserID = '" & CommonFxn.User.ID & "') "
            ElseIf Trim(User) = "0" Then ' My Task
                strQry &= "in (Select pRowID From SubTeamHeader where HeadUserID = '" & CommonFxn.User.ID & "') "
            Else : strQry &= "= '" & User & "' " ' Team Head
            End If


            If Trim(arrParamString(23)) <> "" Then
                strQry &= " And PO.CompanyID='" & Trim(arrParamString(23)) & "' "
            End If

            If Trim(arrParamString(25)) <> "" And Trim(arrParamString(25)) <> "-1" Then
                strQry &= " And Cal.Task_ID=" & Trim(arrParamString(25))
            End If


            If Trim(arrParamString(47)) <> "" Then

                strQry &= " And (PO.pRowID like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' "
                strQry &= " Or PO.IIPONo like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                strQry &= "  Or PO.BuyerPONo like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                strQry &= "  Or (Cal.Other2 like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' And Task_ID=1)  "
                strQry &= "  Or (Cal.Other1 like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' And Task_ID=1)  "
                strQry &= "  Or Item.ItemNo like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                strQry &= "  Or gd.MainDescr like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%'  "
                strQry &= ")"

            End If



            If Trim(arrParamString(24)) <> "" And Trim(arrParamString(24)) <> "0" Then
                sValue = IIf(Val(arrParamString(24)) = 1, "AssignDate", IIf(Val(arrParamString(24)) = 2, "TargetDate", "TComplete"))
                strQry &= " And Convert(DateTime,dbo.[CDate](" & sValue & "),103) Between Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(2))) & "',103) And Convert(DateTime,'" & CommonFxn.DateCheck.GetStringToDate(Trim(arrParamString(3))) & "',103)"
            End If

            If Trim(arrParamString(82)) <> "" And Trim(arrParamString(83)) <> "" Then
                strQry &= "( (Cal.UserID in (" & Trim(arrParamString(82)) & ") And Task_ID=0) Or (Cal.UserID in (" & Trim(arrParamString(83)) & ") And Task_ID=1) )"
            ElseIf Trim(arrParamString(82)) = "" And Trim(arrParamString(83)) <> "" Then
                strQry &= "( (Cal.UserID in (" & Trim(arrParamString(83)) & ") And Task_ID=1) )"
            ElseIf Trim(arrParamString(82)) <> "" And Trim(arrParamString(83)) = "" Then
                strQry &= "( (Cal.UserID in (" & Trim(arrParamString(82)) & ") And Task_ID=0) )"
            End If
            strQry &= " Group By Task_Status"

            strQry &= " Union "


            strQry &= "Select Count(*) As Task, Task_Status  from [Calendar_Data] TODO Where Task_ID=1 And TODO.Task_Status in(1,5) And "

            If Trim(User) = "-1" Then ' All
                strQry &= "  (TODO.UserID = '" & CommonFxn.User.ID & "' And TODO.UserID in  "
                strQry &= " (Select tbl.UserID From (  Select td.UserID from TeamHdr th  Inner join TeamDtl td on td.TeamHdrID = th.pRowID   "
                strQry &= " Inner join SubTeamDtl sd on sd.SubTeamHdrID = td.SubTeamID Where th.CoUserID = '" & CommonFxn.User.ID & "'    UNION  Select d2.UserID From SubTeamDtl d1  "
                strQry &= " Inner join SubTeamHeader h on h.pRowID = d1.SubTeamHdrID   Inner join SubTeamDetail d2 on d2.SubTeamHdrID = h.pRowID  Where d1.UserID = '" & CommonFxn.User.ID & "'  ) "
                strQry &= " tbl Group by tbl.UserID ) )  "
            ElseIf Trim(User) = "0" Then ' My Task
                strQry &= " TODO.UserID = '" & CommonFxn.User.ID & "'"
            Else : strQry &= " TODO.UserID = '" & User & "'"
            End If
            strQry &= " Group By Task_Status"

            strQry &= " ) tbl1 Group By Task_Status " & _
                      " Order by Task_Status desc "

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return "0!0"

            If DataSet.Tables(0).Rows.Count > 0 Then iOverDueTask = Val(DataSet.Tables(0).Rows(0).Item("Task"))

            If DataSet.Tables(0).Rows.Count > 1 Then iPendingTask = Val(DataSet.Tables(0).Rows(1).Item("Task"))

            Return iOverDueTask & "!" & iPendingTask
        End Function
#End Region

#Region "Common Function"

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0

        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region "HTML"
        Public Sub Calendar_HTML()
            'Dim sQry As String
            'Dim ds As DataSet

            '' ----- Load Team Combo --------------------------------------------
            'sQry = " SELECT pRowID As ReturnValues, Team = UserName + ' (' + TeamTypeDescr + ')' From SubTeamHeader" & _
            '       " Where pRowID in (Select SubTeamHdrID From SubTeamDtl where userID = '" & CommonFxn.User.ID & "')"
            'ds = CommonFxn.GetData(sQry)
            '' ------------------------------------------------------------------

            Response.Write("<table width='70%' cellspacing='0' cellpadding='1' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap valign='center' style='padding-top:4px;' align='left'>")


            Response.Write(" <select id='cboTeam' name='cboTeam'  onchange='javascript:OnUserChange()' class='InputBorder questext2 T_Cal_DROP' style='font-size:small;height:30px;' > <option value='0'>My Task</option>")
            ' ----- Bind Team Combo --------------------------------------------
            If DataSet.Tables(0).Rows.Count > 0 Then
                Response.Write(" <option value='-1' selected>All</option>")
            End If

            For i = 0 To DataSet.Tables(0).Rows.Count - 1
                Response.Write("<option value='" & DataSet.Tables(0).Rows(i).Item("ReturnValues") & "'>" & DataSet.Tables(0).Rows(i).Item("Team") & "</option>")
            Next

            If DataSet.Tables(0).Rows.Count > 0 Then Response.Write(" </select>")
            ' ------------------------------------------------------------------


            Response.Write("</td>")
            Response.Write("</tr>")



            Response.Write("<tr>")
            Response.Write("<td nowrap valign='top' align='center'>")

            Response.Write("<table width='100%' cellspacing='0' cellpadding='1' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap valign='middle' align='left'  colspan='2'>")

            'Response.Write("<div class='T_CalHdrbtn'><ul>")
            'Response.Write("<li onclick=javascript:jsOpenReport('TaskCalendar','" & strOptionID & "',-1,0,0,0,'" & FrontObject.FixURL(Trim(strParamString), False) & "','" & FrontObject.FixURL(Trim(strParamText), False) & "','','hdParam','hdParamText','" & btnSearchGo.ClientID & "')><a  href=javascript:jsOpenReport('TaskCalendar','" & strOptionID & "',-1,0,0,0,'" & FrontObject.FixURL(Trim(strParamString), False) & "','" & FrontObject.FixURL(Trim(strParamText), False) & "','','hdParam','hdParamText','" & btnSearchGo.ClientID & "')  title='Filter'>Filter</a></li>")
            'Response.Write("<li onclick=javascript:CurrentMonthReload() ><a  href=javascript:CurrentMonthReload() title='Current Month'>Current Month</a></li>")
            'Response.Write("<li onclick=javascript:AsOnDateTaskSelection(" & System.DateTime.Now.Day & "," & System.DateTime.Now.Month & "," & System.DateTime.Now.Year & ")><a  href=javascript:AsOnDateTaskSelection(" & System.DateTime.Now.Day & "," & (System.DateTime.Now.Month - 1) & "," & System.DateTime.Now.Year & ") title='Current Date'>Current Date</a></li>")
            'Response.Write("</ul></div>")

            Response.Write("<div class='T_CalHdrbtn'>")
            'Response.Write("<button id='BTN_6' name='BTN_6' type='button' class='T_Cal_BTN T_Cal_BTN_L' onclick=javascript:jsOpenReport('TaskCalendar','" & strOptionID & "',-1,0,0,0,'" & FrontObject.FixURL(Trim(strParamString), False) & "','" & FrontObject.FixURL(Trim(strParamText), False) & "','','hdParam','hdParamText','" & btnSearchGo.ClientID & "') >Filter</button>")
            'Response.Write("<button id='BTN_7' name='BTN_7' type='button' class='T_Cal_BTN' onclick='CurrentMonthReload();'>Month</button>")
            Response.Write("<button id='BTN_7' name='BTN_7' type='button' class='T_Cal_BTN T_Cal_BTN_L' onclick='OpenC1Window();'>Search</button>")
            Response.Write("<button id='BTN_8' name='BTN_8' type='button' class='T_Cal_BTN T_Cal_BTN_R' onclick=javascript:AsOnDateTaskSelection(" & System.DateTime.Now.Day & "," & (System.DateTime.Now.Month - 1) & "," & System.DateTime.Now.Year & ") >Today</button>")

           

            Response.Write("</div>")
            Response.Write("</td>")
            Response.Write("<td nowrap valign='middle' align='center' colspan='3' class=''>")

            Response.Write("<a id='ancOverdue' name = 'ancOverdue' style='display:" & IIf(iOverDueTask < 1, "none", "") & "' class='T_Calendar_OverDue' Title='Target date for these task has been expired.' href=javascript:OverDueTaskSelection(" & System.DateTime.Now.Day & "," & (System.DateTime.Now.Month - 1) & "," & System.DateTime.Now.Year & ") >[" & iOverDueTask & " task overdue as on date.]</a>")
            Response.Write("</br></br>")
            Response.Write("<a id='ancPending' name = 'ancPending' style='display:" & IIf(iPendingTask < 1, "none", "") & "' class='T_Calendar_OverDue' Title='Target date for these task is not expired.' href=javascript:OnclickDate(" & System.DateTime.Now.Day & "," & (System.DateTime.Now.Month - 1) & "," & System.DateTime.Now.Year & ",1) >[" & iPendingTask & " task pending as on date.]</a>")

            Response.Write("</td>")
            Response.Write("<td nowrap valign='middle' align='right' colspan='2' class=''>")
            'Response.Write("<div class='T_CalHdrbtn'><ul>")
            'Response.Write("<li id='li_0' name='li_0' style='background-color: #4472B9;' onclick='javascript:OnCalType_Change(0)' title='Monthly' ><a  href='javascript:OnCalType_Change(0)' title='Monthly'  rel='nofollow'>Monthly</a></li>")
            'Response.Write("<li id='li_1' name='li_1' onclick='javascript:OnCalType_Change(1)' title='Weekly'><a  href='javascript:OnCalType_Change(1)' title='Weekly' rel='nofollow'>Weekly</a></li>")
            'Response.Write("<li id='li_2' name='li_2' onclick='javascript:OnCalType_Change(2)' title='Daily'><a  href='javascript:OnCalType_Change(2)' title='Daily' rel='nofollow'>Daily</a></li>")
            'Response.Write("</ul></div>")
            Response.Write("<div class='T_CalHdrbtn'>")
            Response.Write("<button id='BTN_0' name='BTN_0' type='button' class='T_Cal_BTN T_Cal_BTN_L T_Cal_BTN_ACT' onclick='OnCalType_Change(0);'>Monthly</button>")
            Response.Write("<button id='BTN_1' name='BTN_1' type='button' class='T_Cal_BTN' onclick='OnCalType_Change(1);'>Weekly</button>")
            Response.Write("<button id='BTN_2' name='BTN_2' type='button' class='T_Cal_BTN T_Cal_BTN_R' onclick='OnCalType_Change(2);'>Daily</button>")
            Response.Write("</div>")
            Response.Write("</td>")
            Response.Write("</tr>")
            'Response.Write("<tr id='tr_0'  class='T_Calendar_Header' >")
            Response.Write("<tr id='tr_0' class='T_Cal_BG' >")
            Response.Write("<td nowrap valign='middle' align='left' colspan='2' class='BorderLeftSilver BorderTopSilver' style='margin:0;padding:0'>")
            Response.Write("<button id='Anchor_Previous' name='Anchor_Previous' type='button' class='T_Cal_BTN_N_P BorderRightSilver' onclick='T_Calendar_Change(-1);'>PREV</button>")
            'Response.Write("<a href='javascript:T_Calendar_Change(-1)' class='T_CalendarPrevious' id='Anchor_Previous' name='Anchor_Previous'  title='Previous'></a>")
            Response.Write("</td>")
            Response.Write("<td nowrap valign='middle' align='center' colspan='3' class='BorderTopSilver'>")
            Response.Write("<input type='text' id='txt_Descr' style='width:100%; text-align:center;background-Color: transparent;' name='txt_Descr' class='InputNoBorder T_Cal_Heading' readonly   value='' />")
            'Response.Write("<input type='hidden' id='hd_Descr'  name='hd_Descr' value='' />")

            'Response.Write("<select id='cboMonth' name='cboMonth' onchange=javascript:MonthChange()  class='InputBorder questext2' style='width:50px;font-size:x-small;height:22px;' ><option value='0'>Jan</option><option value='1'>Feb</option><option value='2'>Mar</option><option value='3'>Apr</option><option value='4'>May</option><option value='5'>Jun</option><option value='6'>Jul</option><option value='7'>Aug</option><option value='8'>Sep</option><option value='9'>Oct</option><option value='10'>Nov</option><option value='11'>Dec</option></select>")


            'Actual Date Start----------------------------->>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>
            Response.Write("<input type='hidden' id='hd_Day'  name='hd_Day' value='' />")
            Response.Write("<input type='hidden' id='hd_Month' name='hd_Month' value='' />")
            Response.Write("<input type='hidden' id='hd_Year'  name='hd_Year' value='' />")
            Response.Write("<input type='hidden' id='hd_ActualDate'  name='hd_ActualDate' value='' />")
            'Actual Date End------------------------------->>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>

            Response.Write("</td>")
            Response.Write("<td nowrap valign='middle' align='right' colspan='2' class='BorderTopSilver BorderRightSilver' style='margin:0;padding:0'>")
            Response.Write("<button id='Anchor_Next' name='Anchor_Next' type='button' class='T_Cal_BTN_N_P BorderLeftSilver' onclick='T_Calendar_Change(1);'>NEXT</button>")
            ' Response.Write("<a href='javascript:T_Calendar_Change(1)' class='T_CalendarNext' id='Anchor_Next' name='Anchor_Next'  title='Next'></a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")



            Response.Write("<div id='monthlyCal' name='monthlyCal'>")

            Response.Write("<table width='100%' cellspacing='0' cellpadding='1' border='0'>")
            For L = 0 To 6
                Dim iID As Integer
                iID = L * 7

                Response.Write("<tr id='tr_" & L + 1 & "' style=" & IIf(L = 0, "'height:30px'", "'height:60px'") & " >")

                '1
                Response.Write("<td id='TD_" & Val(iID - 6) & "' name='TD_" & Val(iID - 6) & "' width='14%' nowrap  " & IIf(L = 0, "valign='middle' align='center' class='BorderLeftSilver BorderBottomSilver T_Cal_BG BorderTopSilver Bold'", "valign='top' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L = 0 Then
                    Response.Write("<span " & IIf(sWeeklyOff.Substring(1, 1) = 1, "style='color:red;'", "") & ">Mon</span>")
                Else
                    Response.Write("<div id='DDiv_" & Val(iID - 6) & "' name='DDiv_" & Val(iID - 6) & "'  class='questext2 Bold T_Calendar_DateDiv'></div><br><div id='TDiv_" & Val(iID - 6) & "' name='TDiv_" & Val(iID - 6) & "'  ></div>")
                End If
                Response.Write("</td>")

                '2
                Response.Write("<td id='TD_" & Val(iID - 5) & "' name='TD_" & Val(iID - 5) & "' width='14%' nowrap  " & IIf(L = 0, "valign='middle' align='center' class='BorderLeftSilver BorderBottomSilver T_Cal_BG BorderTopSilver Bold'", "valign='top' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L = 0 Then
                    Response.Write("<span " & IIf(sWeeklyOff.Substring(2, 1) = 1, "style='color:red;min-width: 100px;'", "") & ">Tue</span>")
                Else
                    Response.Write("<div id='DDiv_" & Val(iID - 5) & "' name='DDiv_" & Val(iID - 5) & "'  class='questext2 Bold T_Calendar_DateDiv'></div><br><div id='TDiv_" & Val(iID - 5) & "' name='TDiv_" & Val(iID - 5) & "' ></div>")
                End If
                Response.Write("</td>")

                '3
                Response.Write("<td id='TD_" & Val(iID - 4) & "' name='TD_" & Val(iID - 4) & "' width='14%' nowrap  " & IIf(L = 0, "valign='middle' align='center' class='BorderLeftSilver BorderBottomSilver T_Cal_BG BorderTopSilver Bold'", "valign='top' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L = 0 Then
                    Response.Write("<span " & IIf(sWeeklyOff.Substring(3, 1) = 1, "style='color:red;'", "") & ">Wed</span>")
                Else
                    Response.Write("<div id='DDiv_" & Val(iID - 4) & "' name='DDiv_" & Val(iID - 4) & "'  class='questext2 Bold T_Calendar_DateDiv'></div><br><div id='TDiv_" & Val(iID - 4) & "' name='TDiv_" & Val(iID - 4) & "' ></div>")
                End If
                Response.Write("</td>")

                '4
                Response.Write("<td id='TD_" & Val(iID - 3) & "' name='TD_" & Val(iID - 3) & "' width='14%' nowrap  " & IIf(L = 0, "valign='middle' align='center' class='BorderLeftSilver BorderBottomSilver T_Cal_BG BorderTopSilver Bold'", "valign='top' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L = 0 Then
                    Response.Write("<span " & IIf(sWeeklyOff.Substring(4, 1) = 1, "style='color:red;'", "") & ">Thu</span>")
                Else
                    Response.Write("<div id='DDiv_" & Val(iID - 3) & "' name='DDiv_" & Val(iID - 3) & "'  class='questext2 Bold T_Calendar_DateDiv'></div><br><div id='TDiv_" & Val(iID - 3) & "' name='TDiv_" & Val(iID - 3) & "' ></div>")
                End If
                Response.Write("</td>")

                '5
                Response.Write("<td id='TD_" & Val(iID - 2) & "' name='TD_" & Val(iID - 2) & "' width='14%' nowrap  " & IIf(L = 0, "valign='middle' align='center' class='BorderLeftSilver BorderBottomSilver T_Cal_BG BorderTopSilver Bold'", "valign='top' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L = 0 Then
                    Response.Write("<span " & IIf(sWeeklyOff.Substring(5, 1) = 1, "style='color:red;'", "") & ">Fri</span>")
                Else
                    Response.Write("<div id='DDiv_" & Val(iID - 2) & "' name='DDiv_" & Val(iID - 2) & "'  class='questext2 Bold T_Calendar_DateDiv'></div><br><div id='TDiv_" & Val(iID - 2) & "' name='TDiv_" & Val(iID - 2) & "' ></div>")
                End If
                Response.Write("</td>")

                '6
                Response.Write("<td id='TD_" & Val(iID - 1) & "' name='TD_" & Val(iID - 1) & "' width='14%' nowrap  " & IIf(L = 0, "valign='middle' align='center' class='BorderLeftSilver BorderBottomSilver T_Cal_BG BorderTopSilver Bold'", "valign='top' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L = 0 Then
                    Response.Write("<span " & IIf(sWeeklyOff.Substring(6, 1) = 1, "style='color:red;'", "") & ">Sat</span>")
                Else
                    Response.Write("<div id='DDiv_" & Val(iID - 1) & "' name='DDiv_" & Val(iID - 1) & "'  class='questext2 Bold T_Calendar_DateDiv'></div><br><div id='TDiv_" & Val(iID - 1) & "' name='TDiv_" & Val(iID - 1) & "' ></div>")
                End If
                Response.Write("</td>")

                '7
                Response.Write("<td id='TD_" & Val(iID) & "' name='TD_" & Val(iID) & "' width='14%' nowrap  " & IIf(L = 0, "valign='middle' align='center' class='BorderLeftSilver BorderBottomSilver T_Cal_BG BorderTopSilver BorderRightSilver Bold'", "valign='top' class='BorderLeftSilver BorderBottomSilver BorderRightSilver T_Cal_TD' ") & ">")
                If L = 0 Then
                    Response.Write("<span " & IIf(sWeeklyOff.Substring(0, 1) = 1, "style='color:red;'", "") & ">Sun</span>")
                Else
                    Response.Write("<div id='DDiv_" & Val(iID) & "' name='DDiv_" & Val(iID) & "'  class='questext2 Bold T_Calendar_DateDiv'></div><br><div id='TDiv_" & Val(iID) & "' name='TDiv_" & Val(iID) & "' </div>")
                End If
                Response.Write("</td>")


                Response.Write("</tr>")
            Next

            Response.Write("</table>")
            Response.Write("</div>")

            Weekly_HTML()
            Daily_HTML()

            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

        End Sub

        Private Sub Weekly_HTML()

            Response.Write("<div id='WeeklyCal' name='WeeklyCal'  style='display:none;'>")
            Response.Write("<table width='100%' cellspacing='0' cellpadding='1' border='0'>")
            For L = 0 To 2
                Dim iID As Integer
                iID = (L - 1) * 8

                Response.Write("<tr id='Wtr_" & L + 1 & "' style=" & IIf(L < 2, "'height:30px'", "'height:80px'") & ">")


                Response.Write("<td id='TD_" & L & "_" & Val(iID - 6) & "' name='TD_" & L & "_" & Val(iID - 6) & "' width='14%' nowrap  " & IIf(L < 2, "valign='middle' align='center' class='BorderLeftSilver T_Cal_BG " & IIf(L = 0, "BorderTopSilver", "BorderBottomSilver") & " Bold'", "valign='middle' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L < 2 Then
                    Response.Write("<div id='WeeklyDate_1_" & L & "' name='WeeklyDate_1_" & L & "'  " & IIf(sWeeklyOff.Substring(1, 1) = 1, "style='color:red;'", "") & " >" & IIf(L < 1, "Mon", "") & "</div>")
                Else
                    Response.Write("<br><div id='WTDiv_" & Val(iID - 6) & "' name='WTDiv_" & Val(iID - 6) & "' ></div>")
                End If
                Response.Write("</td>")

                '3
                Response.Write("<td id='TD_" & L & "_" & Val(iID - 5) & "' name='TD_" & L & "_" & Val(iID - 5) & "' width='14%' nowrap  " & IIf(L < 2, "valign='middle' align='center' class='BorderLeftSilver T_Cal_BG " & IIf(L = 0, "BorderTopSilver", "BorderBottomSilver") & " Bold'", "valign='middle' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L < 2 Then
                    Response.Write("<div  id='WeeklyDate_2_" & L & "' name='WeeklyDate_2_" & L & "' " & IIf(sWeeklyOff.Substring(2, 1) = 1, "style='color:red;'", "") & " >" & IIf(L < 1, "Tue", "") & "</div>")
                Else
                    Response.Write("<br><div id='WTDiv_" & Val(iID - 5) & "' name='WTDiv_" & Val(iID - 5) & "' ></div>")
                End If
                Response.Write("</td>")

                '4
                Response.Write("<td id='TD_" & L & "_" & Val(iID - 4) & "' name='TD_" & L & "_" & Val(iID - 4) & "' width='14%'  nowrap  " & IIf(L < 2, "valign='middle' align='center' class='BorderLeftSilver T_Cal_BG " & IIf(L = 0, "BorderTopSilver", "BorderBottomSilver") & " Bold'", "valign='middle' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L < 2 Then
                    Response.Write("<div  id='WeeklyDate_3_" & L & "' name='WeeklyDate_3_" & L & "'  " & IIf(sWeeklyOff.Substring(3, 1) = 1, "style='color:red;'", "") & " >" & IIf(L < 1, "Wed", "") & "</div>")
                Else
                    Response.Write("<br><div id='WTDiv_" & Val(iID - 4) & "' name='WTDiv_" & Val(iID - 4) & "' ></div>")
                End If
                Response.Write("</td>")

                '5
                Response.Write("<td id='TD_" & L & "_" & Val(iID - 3) & "' name='TD_" & L & "_" & Val(iID - 3) & "' width='14%' nowrap  " & IIf(L < 2, "valign='middle' align='center' class='BorderLeftSilver T_Cal_BG " & IIf(L = 0, "BorderTopSilver", "BorderBottomSilver") & " Bold'", "valign='middle' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L < 2 Then
                    Response.Write("<div  id='WeeklyDate_4_" & L & "' name='WeeklyDate_4_" & L & "'  " & IIf(sWeeklyOff.Substring(4, 1) = 1, "style='color:red;'", "") & ">" & IIf(L < 1, "Thu", "") & "</div>")
                Else
                    Response.Write("<br><div id='WTDiv_" & Val(iID - 3) & "' name='WTDiv_" & Val(iID - 3) & "' ></div>")
                End If
                Response.Write("</td>")

                '6
                Response.Write("<td  id='TD_" & L & "_" & Val(iID - 2) & "' name='TD_" & L & "_" & Val(iID - 2) & "' width='14%' nowrap  " & IIf(L < 2, "valign='middle' align='center' class='BorderLeftSilver T_Cal_BG " & IIf(L = 0, "BorderTopSilver", "BorderBottomSilver") & " Bold'", "valign='middle' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L < 2 Then
                    Response.Write("<div  id='WeeklyDate_5_" & L & "' name='WeeklyDate_5_" & L & "'  " & IIf(sWeeklyOff.Substring(5, 1) = 1, "style='color:red;'", "") & " >" & IIf(L < 1, "Fri", "") & "</div>")
                Else
                    Response.Write("<br><div id='WTDiv_" & Val(iID - 2) & "' name='WTDiv_" & Val(iID - 2) & "' ></div>")
                End If
                Response.Write("</td>")

                '6
                Response.Write("<td id='TD_" & L & "_" & Val(iID - 1) & "' name='TD_" & L & "_" & Val(iID - 1) & "' width='14%' nowrap  " & IIf(L < 2, "valign='middle' align='center' class='BorderLeftSilver T_Cal_BG " & IIf(L = 0, "BorderTopSilver", "BorderBottomSilver") & " Bold'", "valign='middle' class='BorderLeftSilver BorderBottomSilver T_Cal_TD' ") & ">")
                If L < 2 Then
                    Response.Write("<div  id='WeeklyDate_6_" & L & "' name='WeeklyDate_6_" & L & "'  " & IIf(sWeeklyOff.Substring(6, 1) = 1, "style='color:red;'", "") & " >" & IIf(L < 1, "Sat", "") & "</div>")
                Else
                    Response.Write("<br><div id='WTDiv_" & Val(iID - 1) & "' name='WTDiv_" & Val(iID - 1) & "' ></div>")
                End If
                Response.Write("</td>")


                '7
                Response.Write("<td id='TD_" & L & "_" & iID & "' name='TD_" & L & "_" & iID & "'  width='14%' nowrap  " & IIf(L < 2, "valign='middle' align='center' class='BorderLeftSilver T_Cal_BG " & IIf(L = 0, "BorderTopSilver", "BorderBottomSilver") & " BorderRightSilver Bold'", "valign='middle' class='BorderLeftSilver BorderBottomSilver BorderRightSilver T_Cal_TD' ") & ">")
                If L < 2 Then
                    Response.Write("<div  id='WeeklyDate_7_" & L & "' name='WeeklyDate_7_" & L & "'  " & IIf(sWeeklyOff.Substring(0, 1) = 1, "style='color:red;'", "") & " >" & IIf(L < 1, "Sun", "") & "</div>")
                Else
                    Response.Write("<br><div id='WTDiv_" & Val(iID) & "' name='WTDiv_" & Val(iID) & "' ></div>")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")


            Next
            Response.Write("</table>")

            Response.Write("</div>")
        End Sub

        Private Sub Daily_HTML()

            Dim strTnADelayDays As String
            Dim iTnAMinDays, iTnAMaxDays As Integer
            strTnADelayDays = FrontObject.RetrieveInfo("CompanyMaster", "1=1", " isnull(TnABackDateAcceptance,-1) ")
            iTnAMinDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMinDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")))
            iTnAMaxDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMaxDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")))

            Response.Write("<div id='DailyCal' name='DailyCal' style='display:none;'>")
            Response.Write("<table width='100%' cellspacing='0' cellpadding='1' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap  valign='top' align='center' class='BorderLeftSilver BorderRightSilver BorderBottomSilver BorderTopSilver Bold' ><br>")


            Response.Write("<table id='tblDaily_DataHeader' name='tblDaily_Data' width='100%' cellspacing='0' cellpadding='1' border='0'>")
            Response.Write("<tr height='30px'>")
            Response.Write("<td nowrap  valign='middle' align='left' class='BorderLeftSilver silver BorderTopSilver Bold' >")
            Response.Write("Filter:  <select id='cboTaskType' name='cboTaskType'  onchange='javascript:OnDailyTabChange()'  class='InputBorder questext2' style='width:50px;font-size:x-small;height:22px;' ><option value='-1'>All</option><option value='0'>TNA</option><option value='1'>To-Do</option></select>")
            Response.Write("   <select id='cboStatus' name='cboStatus'  onchange='javascript:OnDailyTabChange()'  class='InputBorder questext2' style='width:50px;font-size:x-small;height:22px;' ><option value='-1'>All</option><option value='0'>Assign</option><option value='1'>Pending</option><option value='2'>Due</option><option value='3'>Complete</option></select>")
            Response.Write("</td>")

            Response.Write("<td nowrap  valign='middle' align='right' class='BorderRightSilver silver BorderTopSilver Bold' >")
            Response.Write("Sort By:  <select id='cboOrderBy' name='cboOrderBy'  onchange='javascript:OnDailyTabChange()'  class='InputBorder questext2' style='width:50px;font-size:x-small;height:22px;' ><option value='0'>Task Type</option><option value='1'>Status</option><option value='2'>Assign Date</option><option value='3'>Due Date</option><option value='4'>Completed Date</option><option value='5'>Responsible Person</option></select>")
            Response.Write("  <select id='cboOrderByStatus' name='cboOrderByStatus'  onchange='javascript:OnDailyTabChange()'  class='InputBorder questext2' style='width:50px;font-size:x-small;height:22px;' ><option value='ASC'>ASC</option><option value='DESC'>DESC</option></select>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("<table id='tblDaily_Data' name='tblDaily_Data' width='90%' cellspacing='0' cellpadding='1' border='0'>")
            Response.Write("</table>")
            'Response.Write("</div>")
            Response.Write("<br></td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("<input type='hidden' id='blnGraceDay' value='" + strTnADelayDays + "' name='blnGraceDay'>")
            Response.Write("<input type='hidden' id='hdTnAMinDays' value=" + CStr(iTnAMinDays) + " name='hdTnAMinDays'>")
            Response.Write("<input type='hidden' id='hdTnAMaxDays' value=" + CStr(iTnAMaxDays) + " name='hdTnAMaxDays'>")
            Response.Write("<input type='hidden' id='hdTaskCalendar_DailyDate' value='' name='hdTaskCalendar_DailyDate'>")
            Response.Write("</div>")
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim CurrentMonth, CurrentYear As Integer
            CurrentMonth = System.DateTime.Now.Month : CurrentYear = System.DateTime.Now.Year
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='/ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='/ajax/BuyerEaseBH.TaskCalendar,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("DateFunctions", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/DateFunctions.js")
            Page.ClientScript.RegisterClientScriptInclude("TaskCalendar_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/TaskCalendar.js")
            '' ----------------------------------------------------------------------
            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('TASKCALENDAR',TaskCalendar, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '' ----------------------------------------------------------------------

            'Task Calendar-----------------------------------------------------------------By Deepak
            'If dt_TaskList.Rows.Count > 0 Then
            '    For T = 0 To dt_TaskList.Rows.Count - 1
            '        sbScript.Append(" Fill_TaskArray(")
            '        sbScript.Append(" '" & Trim(dt_TaskList.Rows(T).Item("Type")) & "', ")
            '        sbScript.Append(" '" & Trim(dt_TaskList.Rows(T).Item("T_RowID")) & "', ")
            '        sbScript.Append(" " & Val(dt_TaskList.Rows(T).Item("Status")) & ", ")
            '        sbScript.Append(" " & (dt_TaskList.Rows(T).Item("T_AssignDate")) & ", ")
            '        sbScript.Append(" " & (dt_TaskList.Rows(T).Item("T_DueDate")) & ", ")
            '        sbScript.Append(" " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dt_TaskList.Rows(T).Item("T_CompleteDt"))) & " ")
            '        sbScript.Append(");" & vbNewLine)
            '    Next
            'End If


            sbScript.Append(" sWeeklyOff = '" & sWeeklyOff & "';" & vbNewLine)
            sbScript.Append(" T_CalendarBind(" & CurrentMonth & "," & CurrentYear & "); " & vbNewLine)
            'Task Calendar-----------------------------------------------------------------By Deepak


            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)


            If blnRefresh Then
                sbScript.Append("var oObj, oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("if(oForm != null) {" & vbNewLine)

                sbScript.Append("   oObj = GetParentObjectByID('btnReload');" & vbNewLine)

                sbScript.Append("   if(oObj != null) oObj.onclick();" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
            End If


            sbScript.Append("}" & vbNewLine)


            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------


            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region
    End Class

End Namespace
