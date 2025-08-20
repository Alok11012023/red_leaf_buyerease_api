Namespace BuyerEaseBH
    Partial Class PMActivityEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public DataSet As DataSet
        Public dtHdr, dtGrpAct, dtActivity, dtVendorAct, dtSeqNo As DataTable
        Public strOptionID, strAuditLog, strpRowID, strHdrID As String
        Public intDtFormat, intMode, intCloseMe As Integer
        Public blnRefresh As Boolean

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strHdrID = Trim(Request("HdrID"))
            strpRowID = Trim(Request("RowID"))
            intMode = Val(Request("Mode"))

            If Trim(Request("hdPMRowID")) <> "" Then strpRowID = Trim(Request("hdPMRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            Me.Title = IIf(Trim(dtHdr.Rows(0).Item("TeamID")) = "", "Product Development Group - Activity", Trim(dtHdr.Rows(0).Item("Team")) & " - Activity")

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")
            btnSubmit.Visible = IIf(intMode > 0, True, False)
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " L O A D          D A T A "

        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drTemp As DataRow
            Dim blnEdit As Boolean

            ' -- Load Hdr -------------------------------------
            strQry = " Select PTH.pRowID, PTH.ProjectDescr, PTH.CreationDate, " & _
                     " ISNULL(PTH.TeamID,'') As TeamID, " & _
                     " ISNULL(TH.TeamDescr,'') As Team, PTH.Status " & _
                     " From ProjectTrackerHdr PTH " & _
                     " Left Join TeamHdr TH On TH.pRowID = PTH.TeamID " & _
                     " Where PTH.pRowID = '" & Trim(strHdrID) & "'"
            ' -------------------------------------------------

            ' -- Load Group Activity --------------------------
            strQry &= "            " & Chr(253) & "            " & _
                    " Select '' As GroupActID, '[No Group]' As GroupActivity " & _
                    "       Union  " & _
                    " Select pRowID As GroupActID, GroupActivity " & _
                    " From ProjectTrackerGroupActivityMst " & _
                    " Where HdrID = '" & Trim(strHdrID) & "' " & _
                    " Order by GroupActID "
            ' -------------------------------------------------

            ' -- Load Activity --------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                    " Select Act.pRowID, Act.HdrID, " & _
                    " ISNULL(Act.GroupActivityID,'') As GroupActivityID, " & _
                    " ISNULL(grpActMst.GroupActivity,'') As GroupActivity, " & _
                    " Act.ActivityDesc, Act.ActivityType, " & _
                    " Act.StartDate, Act.EndDate, Act.CompletionDate " & _
                    " From ProjectTrackerActivity Act " & _
                    " Left Join ProjectTrackerGroupActivityMst grpActMst On grpActMst.pRowID = Act.GroupActivityID " & _
                    "       And grpActMst.HdrID = Act.HdrID " & _
                    " Where Act.HdrID = '" & Trim(strHdrID) & "' " & _
                    " And Act.pRowID = '" & Trim(strpRowID) & "' "
            ' -------------------------------------------------

            ' -- Load Vendor-----------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                    " Select VenAct.pRowID, PTven.pRowID as PTvendorRowID, " & _
                    " ISNULL(AssoHdr.DisplayName,'') as VendorDescr, " & _
                    " PTven.VendorID, PTven.chkActive, " & _
                    " ISNULL(VenAct.ActivityID,'') As ActivityID, ISNULL(VenAct.VendorRowID,'') As VendorRowID, " & _
                    " ISNULL(VenAct.IsSelect,0) As IsSelect, " & _
                    " VenAct.StartDate, VenAct.EndDate, VenAct.CompletionDate " & _
                    " From ProjectTrackerVendor PTven " & _
                    " Left Join AssoHeader AssoHdr On AssoHdr.pRowID = PTven.VendorID " & _
                    " Left Join ProjectTrackerVendorActivity VenAct On VenAct.VendorRowID = PTven.pRowID " & _
                    "       And VenAct.HdrID = PTven.HdrID " & _
                    " Where PTven.HdrID = '" & Trim(strHdrID) & "' " & _
                    "       And VenAct.ActivityID = '" & Trim(strpRowID) & "' " & _
                    "               UNION               " & _
                    " Select '' as pRowID, PTven.pRowID as PTvendorRowID, " & _
                    " ISNULL(AssoHdr.DisplayName,'') as VendorDescr, " & _
                    " PTven.VendorID, PTven.chkActive, " & _
                    " '' As ActivityID, '' As VendorRowID, 0 As IsSelect, " & _
                    " Null As StartDate, Null As EndDate, Null CompletionDate " & _
                    " From ProjectTrackerVendor PTven " & _
                    " Left Join AssoHeader AssoHdr On AssoHdr.pRowID = PTven.VendorID " & _
                    " Where PTven.HdrID = '" & Trim(strHdrID) & "' " & _
                    "       And PTven.chkActive = 1 " & _
                    "       And PTven.pRowID Not In (Select VA.VendorRowID " & _
                    "                   From ProjectTrackerVendorActivity VA " & _
                    "                   Where VA.VendorRowID = PTven.pRowID " & _
                    "                       And VA.ActivityID = '" & Trim(strpRowID) & "' ) " & _
                    " Order by IsSelect desc, chkActive desc "
            ' -------------------------------------------------

            ' -- Load Vendor-----------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                    " Select ISNULL(Max(SeqNo),0) as SeqNo " & _
                    " From ProjectTrackerGroupActivityMst " & _
                    " Where HdrID = '" & Trim(strHdrID) & "'"
            ' -------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            dtGrpAct = DataSet.Tables(1)
            dtActivity = DataSet.Tables(2)
            dtVendorAct = DataSet.Tables(3)
            dtSeqNo = DataSet.Tables(4)

            If dtActivity.Rows.Count < 1 Then
                strpRowID = ""
                drTemp = dtActivity.NewRow()
                drTemp("pRowID") = ""
                drTemp("HdrID") = Trim(strHdrID)
                drTemp("GroupActivityID") = ""
                drTemp("GroupActivity") = ""
                drTemp("ActivityDesc") = ""
                drTemp("ActivityType") = 0
                dtActivity.Rows.Add(drTemp)
            Else
                ' ---- Set Mode ----------------------------------------------------
                blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")

                If intMode = 1 Then
                    If CommonFxn.User.ContactType > 0 Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
                Else
                    intMode = IIf(blnEdit, 2, 0)
                End If

                '-----------------------------------------
                If (dtHdr.Rows(0).Item("Status") = "20" Or dtHdr.Rows(0).Item("Status") = "30" Or dtHdr.Rows(0).Item("Status") = "60") Then
                    intMode = 0
                End If

                btnSubmit.Visible = intMode > 0
            End If

            If Not IsPostBack Then
                FrontObject.FillDropDown(cboGrpAct, dtGrpAct)
                FrontObject.FindDropDown(cboGrpAct, Trim(dtActivity.Rows(0).Item("GroupActivityID")))
            End If

            If Trim(strpRowID) <> "" Then
                cboGrpAct.Enabled = False
            End If
            Return True
        End Function

#End Region

#Region " S A V E          D A T A "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim strQry, strGrpActRowID As String
            Dim blnActivity, blnVendorActivity As Boolean

            strGrpActRowID = ""

            ' -- Get Form Values to Datatables ------------------------------------
            blnActivity = GetActivityDetails()
            blnVendorActivity = GetVendorActivityDetails()
            ' ---------------------------------------------------------------------

            ' ---Connection to the Database----------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            ' ---------------------------------------------------------------------

            ' ---Saving -----------------------------------------------------------
            If blnActivity Then

                ' --Save Activity -------------------------------------------------
                If strpRowID = "" Then

                    ' --Save Group Activity in Mst ------------------------------------
                    If Trim(dtActivity.Rows(0).Item("GroupActivity")) <> "" And cboGrpAct.SelectedItem.Value = "" Then
                        strGrpActRowID = CommonFxn.GenerateNewID("ProjectTrackerGroupActivityMst")
                        strQry = " Insert into ProjectTrackerGroupActivityMst " & _
                            " ( pRowID, LocID, HdrID, GroupActivity, SeqNo, " & _
                            " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt) " & _
                            " Values ('" & Trim(strGrpActRowID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strHdrID) & "', " & _
                            " '" & Replace(Trim(dtActivity.Rows(0).Item("GroupActivity")), "'", "''") & "', " & _
                            " " & Val(Val(dtSeqNo.Rows(0).Item("SeqNo")) + 1) & ", " & _
                            " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), " & _
                            " '" & Trim(CommonFxn.User.ID) & "', getdate()) "

                        If CommonFxn.ExecuteQuery(strQry, Trim(strpRowID), "Insertion", "ProjectTrackerGroupActivityMst") < 0 Then
                            ErrorCode2Msg("Could not Insert Group Avtivity!!")
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            Exit Sub
                        End If
                    End If
                    ' -----------------------------------------------------------------

                    strpRowID = CommonFxn.GenerateNewID("ProjectTrackerActivity")
                    strQry = " Insert into ProjectTrackerActivity ( pRowID, LocID, " & _
                        " HdrID, GroupActivityID, ActivityDesc, ActivityType, " & _
                        " StartDate, EndDate, CompletionDate, " & _
                        " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt) " & _
                        " Values ('" & Trim(strpRowID) & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(strHdrID) & "', " & _
                        " " & IIf(cboGrpAct.SelectedValue = "", IIf(Trim(strGrpActRowID) = "", "Null", "'" & Trim(strGrpActRowID) & "'"), "'" & cboGrpAct.SelectedItem.Value & "'") & ", " & _
                        " '" & Replace(Trim(dtActivity.Rows(0).Item("ActivityDesc")), "'", "''") & "', " & _
                        " " & Val(dtActivity.Rows(0).Item("ActivityType")) & ", " & _
                        " " & IIf(Val(dtActivity.Rows(0).Item("ActivityType")) = 0, IIf(dtActivity.Rows(0).Item("StartDate") Is DBNull.Value, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivity.Rows(0).Item("StartDate"), intDtFormat), intDtFormat)), "Null") & ", " & _
                        " " & IIf(Val(dtActivity.Rows(0).Item("ActivityType")) = 0, IIf(dtActivity.Rows(0).Item("EndDate") Is DBNull.Value, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivity.Rows(0).Item("EndDate"), intDtFormat), intDtFormat)), "Null") & ", " & _
                        " " & IIf(Val(dtActivity.Rows(0).Item("ActivityType")) = 0, IIf(dtActivity.Rows(0).Item("CompletionDate") Is DBNull.Value, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivity.Rows(0).Item("CompletionDate"), intDtFormat), intDtFormat)), "Null") & ", " & _
                        " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), " & _
                        " '" & Trim(CommonFxn.User.ID) & "', getdate()) "

                    If CommonFxn.ExecuteQuery(strQry, Trim(strpRowID), "Insertion", "ProjectTrackerActivity") < 0 Then
                        ErrorCode2Msg("Could not Insert Activity!!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                Else
                    strQry = " Update ProjectTrackerActivity Set " & _
                        " ActivityDesc = '" & Replace(Trim(dtActivity.Rows(0).Item("ActivityDesc")), "'", "''") & "', " & _
                        " ActivityType = " & Val(dtActivity.Rows(0).Item("ActivityType")) & ", " & _
                        " StartDate = " & IIf(Val(dtActivity.Rows(0).Item("ActivityType")) = 0, IIf(dtActivity.Rows(0).Item("StartDate") Is DBNull.Value, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivity.Rows(0).Item("StartDate"), intDtFormat), intDtFormat)), "Null") & ", " & _
                        " EndDate = " & IIf(Val(dtActivity.Rows(0).Item("ActivityType")) = 0, IIf(dtActivity.Rows(0).Item("EndDate") Is DBNull.Value, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivity.Rows(0).Item("EndDate"), intDtFormat), intDtFormat)), "Null") & ", " & _
                        " CompletionDate = " & IIf(Val(dtActivity.Rows(0).Item("ActivityType")) = 0, IIf(dtActivity.Rows(0).Item("CompletionDate") Is DBNull.Value, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivity.Rows(0).Item("CompletionDate"), intDtFormat), intDtFormat)), "Null") & ", " & _
                        " recDt=getdate(), recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                        " Where pRowID = '" & Trim(strpRowID) & "' "

                    If CommonFxn.ExecuteQuery(strQry, Trim(strpRowID), "Updation", "ProjectTrackerActivity") < 0 Then
                        ErrorCode2Msg("Could not Update Activity!!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                End If
                ' -----------------------------------------------------------------
                
            End If
            ' ---------------------------------------------------------------------
            If blnVendorActivity Then If Not SaveVendorDetails() Then Exit Sub

            CommonFxn.ExecuteQuery("Commit Tran")
            LoadDataTables()
            ErrorCode2Msg()
            blnRefresh = True
            ' ---------------------------------------------------------------------
        End Sub

        Private Function GetActivityDetails() As Boolean
            Dim blnDirty As Boolean

            blnDirty = GetOneValuesToOneField("GroupActivityID", cboGrpAct.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("ActivityType", Request("hdActType"), blnDirty)
            blnDirty = GetOneValuesToOneField("GroupActivity", Request("txtGroupActivity"), blnDirty)
            blnDirty = GetOneValuesToOneField("ActivityDesc", Request("txtActivity"), blnDirty)

            blnDirty = GetOneValuesToOneField("StartDate", Request("txtPrjStartDt"), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("EndDate", Request("txtPrjEndDt"), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("CompletionDate", Request("txtPrjCompleteDt"), blnDirty, "D")

            GetActivityDetails = blnDirty
        End Function

        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtActivity.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtActivity.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtActivity.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtActivity.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtActivity.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtActivity.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtActivity.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dtActivity.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtActivity.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function

        Private Function GetVendorActivityDetails() As Boolean
            Dim drVenDetail(), drVenNew As DataRow
            Dim arrVen(), arrRowVen() As String
            Dim intCount As Integer

            If Trim(Request("hdVendorDetail")) = "" Then Return False

            arrRowVen = Split(Trim(Request("hdVendorDetail")), "~")
            If IsNothing(arrRowVen) Then Return False

            For intCount = 0 To arrRowVen.Length - 1
                arrVen = Split(arrRowVen(intCount), "|")
                If arrVen.Length < 7 Then ReDim Preserve arrRowVen(6)
                drVenDetail = dtVendorAct.Select("pRowID='" & Trim(arrVen(0)) & "' and PTvendorRowID = '" & Trim(arrVen(1)) & "'")

                If drVenDetail.Length = 0 Then
                    drVenNew = dtVendorAct.NewRow()
                    drVenNew.Item("pRowID") = ""
                    drVenNew.Item("PTvendorRowID") = Trim(arrVen(1))
                    drVenNew.Item("VendorDescr") = Trim(arrVen(2))
                    drVenNew.Item("IsSelect") = Val(arrVen(3))
                    If Trim(arrVen(4)) <> "" Then drVenNew.Item("StartDate") = CommonFxn.DateCheck.GetNearestDate(arrVen(4), intDtFormat)
                    If Trim(arrVen(5)) <> "" Then drVenNew.Item("EndDate") = CommonFxn.DateCheck.GetNearestDate(arrVen(5), intDtFormat)
                    If Trim(arrVen(6)) <> "" Then drVenNew.Item("CompletionDate") = CommonFxn.DateCheck.GetNearestDate(arrVen(6), intDtFormat)
                    dtVendorAct.Rows.Add(drVenNew)
                    GetVendorActivityDetails = True
                Else
                    'If drVenDetail(0).Item("PTvendorRowID") <> Trim(arrVen(1)) _
                    '        Or drVenDetail(0).Item("VendorDescr") <> Trim(arrVen(2)) _
                    '        Or drVenDetail(0).Item("IsSelect") <> Val(arrVen(3)) _
                    '        Or drVenDetail(0).Item("StartDate") <> CommonFxn.DateCheck.GetNearestDate(arrVen(4), intDtFormat) _
                    '        Or drVenDetail(0).Item("EndDate") <> CommonFxn.DateCheck.GetNearestDate(arrVen(5), intDtFormat) _
                    '        Or drVenDetail(0).Item("CompletionDate") <> CommonFxn.DateCheck.GetNearestDate(arrVen(6), intDtFormat) Then

                    drVenDetail(0).Item("PTvendorRowID") = Trim(arrVen(1))
                    drVenDetail(0).Item("VendorDescr") = Trim(arrVen(2))
                    drVenDetail(0).Item("IsSelect") = Val(arrVen(3))
                    If Trim(arrVen(4)) <> "" Then drVenDetail(0).Item("StartDate") = CommonFxn.DateCheck.GetNearestDate(arrVen(4), intDtFormat)
                    If Trim(arrVen(5)) <> "" Then drVenDetail(0).Item("EndDate") = CommonFxn.DateCheck.GetNearestDate(arrVen(5), intDtFormat)
                    If Trim(arrVen(6)) <> "" Then drVenDetail(0).Item("CompletionDate") = CommonFxn.DateCheck.GetNearestDate(arrVen(6), intDtFormat)
                    GetVendorActivityDetails = True
                    'End If
                End If
            Next
        End Function

        Private Function SaveVendorDetails() As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String

            For i = 0 To dtVendorAct.Rows.Count - 1
                If Trim(dtVendorAct.Rows(i).Item("pRowID")) = "" Then
                    If dtVendorAct.Rows(i).Item("IsSelect") = 1 Then
                        ' Insert
                        strNewID = CommonFxn.GenerateNewID("ProjectTrackerVendorActivity")
                        Qry = " Insert into ProjectTrackerVendorActivity " & _
                                " (pRowID, LocID, HdrID, ActivityID, VendorRowID, " & _
                                " IsSelect, StartDate, EndDate, CompletionDate, " & _
                                " recEnable, recDirty, recAddUser, recAddDt, " & _
                                " recUser, recDt) " & _
                                " Values ('" & Trim(strNewID) & "', " & _
                                " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(strHdrID) & "', '" & Trim(strpRowID) & "', " & _
                                " '" & Trim(dtVendorAct.Rows(i).Item("PTvendorRowID")) & "', " & _
                                " " & Val(dtVendorAct.Rows(i).Item("IsSelect")) & ", " & _
                                " " & IIf(Val(dtVendorAct.Rows(i).Item("IsSelect")) = 0, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtVendorAct.Rows(i).Item("StartDate"), intDtFormat), intDtFormat)) & ", " & _
                                " " & IIf(Val(dtVendorAct.Rows(i).Item("IsSelect")) = 0, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtVendorAct.Rows(i).Item("EndDate"), intDtFormat), intDtFormat)) & ", " & _
                                " " & IIf(Val(dtVendorAct.Rows(i).Item("IsSelect")) = 0, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtVendorAct.Rows(i).Item("CompletionDate"), intDtFormat), intDtFormat)) & ", " & _
                                " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), " & _
                                " '" & Trim(CommonFxn.User.ID) & "', getdate() )"

                        If CommonFxn.ExecuteQuery(Qry, Trim(strNewID), "Insertion", "ProjectTrackerVendorActivity") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Insert the Vendor Record!")
                            Return False
                        End If
                    End If

                Else
                    Qry = " Update ProjectTrackerVendorActivity Set " & _
                            " IsSelect = " & Val(dtVendorAct.Rows(i).Item("IsSelect")) & ", " & _
                            " StartDate = " & IIf(Val(dtVendorAct.Rows(i).Item("IsSelect")) = 0, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtVendorAct.Rows(i).Item("StartDate"), intDtFormat), intDtFormat)) & ", " & _
                            " EndDate = " & IIf(Val(dtVendorAct.Rows(i).Item("IsSelect")) = 0, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtVendorAct.Rows(i).Item("EndDate"), intDtFormat), intDtFormat)) & ", " & _
                            " CompletionDate = " & IIf(Val(dtVendorAct.Rows(i).Item("IsSelect")) = 0, "Null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtVendorAct.Rows(i).Item("CompletionDate"), intDtFormat), intDtFormat)) & ", " & _
                            " recEnable = 1, recDirty = 1, " & _
                            " recDt = getdate(), recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                            " Where pRowID = '" & Trim(dtVendorAct.Rows(i).Item("pRowID")) & "'"

                    If CommonFxn.ExecuteQuery(Qry, Trim(dtVendorAct.Rows(i).Item("pRowID")), "Updation", "ProjectTrackerVendorActivity") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Update the Vendor record!")
                        Return False
                    End If
                End If

            Next
            Return True
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PMACTIVITYENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

    
End Namespace
