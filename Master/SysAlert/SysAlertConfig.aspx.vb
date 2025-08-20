Namespace BuyerEaseBH

    Partial Class SysAlertConfig
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public ds As DataSet
        Public dtActivity As DataTable

        Public strOptionID, strMainID, strValue As String
        Public intDtFormat, intOpenMode, intMode As Integer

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(SysAlertConfig))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strMainID = Trim(Request("MainID"))
            intOpenMode = Request("OpenMode")
            intMode = Val(Request("intMode"))
            If Trim(strMainID) = "" Then strMainID = "05"

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not Page.IsPostBack Then
                FrontObject.FillDropDown(cboAlertType, "PO Tracking~045|Sample Tracking~047|Task to-do~048|MRP Tracking~049||Stock-FG~050||Stock-RM~051||Enquiry~052")
            End If

            cboAlertType_SelectedIndexChanged(sender, e)
            btnUpdate.Attributes.Add("onclick", "return SysAlertConfig_Save()")

            Me.Title = "Configuration - Alerts & Exceptions"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Protected Sub cboAlertType_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboAlertType.SelectedIndexChanged
            Dim strQry As String
            If Val(cboAlertType.SelectedValue.ToString) < 50 Then
                ' -- Load Activities --------------------------------------------- 
                strQry = "Select cfg.ActivityGenID, ISNULL(cfg.ActivityHCID,'') As ActivityHCID, " & _
                    " ActivityDescr = lTrim(rTrim(gdAct.MainDescr)) + (Case When sysAct.SubDescr is not null Then ' - '+lTrim(rTrim(sysAct.SubDescr)) Else '' End), " & _
                    " cfg.ExceptionDays0, cfg.ExceptionDays1, cfg.ExceptionDays2, cfg.ExceptionDays3, " & _
                    " cfg.IntimationDays1, cfg.IntimationDays2, cfg.IntimationDays3, " & _
                    " cfg.ExceptionDays10, cfg.ExceptionDays20, cfg.IntimationDays10, cfg.IntimationDays20, " & _
                    " cfg.SeqNo, 1 As IsSelected, 0 As recDirty " & _
                    " From sysAlertConfig cfg "
                If cboAlertType.SelectedItem.Text = "MRP Tracking" Then
                    strQry &= " Inner Join GenMst gdAct on gdAct.GenID = '045' And gdAct.pGenRowID = cfg.ActivityGenID "
                Else
                    strQry &= " Inner Join GenMst gdAct on gdAct.GenID = cfg.AlertType And gdAct.pGenRowID = cfg.ActivityGenID "
                End If
                strQry &= " Left Join sysData22 sysAct on sysAct.GenID='46' And sysAct.numVal1 = 1 " & _
                    " 	        And Convert(int,sysAct.MainID) = gdAct.numVal3 And gdAct.numVal3 Between 5 And 8 And sysAct.SubID = cfg.ActivityHCID " & _
                    " Where cfg.AlertType = '" & cboAlertType.SelectedValue & "' " & _
                    " Order by cfg.SeqNo, cfg.ActivityGenID "
            Else
                ' -- Load Activities --------Added by Vinay Rai for sys Alerts------08/Dec/2014------------------------------- 
                strQry = "Select cfg.SysActivityID ActivityGenID, ISNULL(cfg.ActivityHCID,'') As ActivityHCID, " & _
                    " MainDescr ActivityDescr ,cfg.ExceptionDays0, cfg.ExceptionDays1, cfg.ExceptionDays2, cfg.ExceptionDays3, " & _
                    " cfg.IntimationDays1, cfg.IntimationDays2, cfg.IntimationDays3, " & _
                    " cfg.ExceptionDays10, cfg.ExceptionDays20, cfg.IntimationDays10, cfg.IntimationDays20, " & _
                    " cfg.SeqNo, 1 As IsSelected, 0 As recDirty " & _
                    " From sysAlertConfig cfg  " & _
                    " Inner Join sysAlertActivity gdAct on gdAct.GenID = '" & cboAlertType.SelectedValue & "' And gdAct.MainId = cfg.SysActivityID  " & _
                    " Where cfg.AlertType = '" & cboAlertType.SelectedValue & "' " & _
                    " Order by cfg.SeqNo, cfg.ActivityGenID "
            End If
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtActivity = ds.Tables(0)
            ' ===========================================================================================================

            ' == Check User Rights ======================================================================================
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", strMainID), 2, 0)
            btnUpdate.Visible = intMode <> 0
            ' ===========================================================================================================

        End Sub
#End Region

#Region " Display Data "
        Protected Function BuildClientSideScript_SysAlertConfig() As String
            Dim iLoop As Integer
            Dim strSomeScript, strChkValue, strNumValue As String

            'If IsNothing(dtFormContent) Then Return ""
            'If dtFormContent.Rows.Count < 1 Then Return ""

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("SysAlertConfigJS", "SysAlertConfig.js")
            strSomeScript &= "SysAlertConfig_setVars(2, " & CommonFxn.User.ScreenType & ",'" & Trim(cboAlertType.SelectedValue) & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtActivity.Rows.Count - 1
                strChkValue = "" : strNumValue = ""
                GetDayApplicability(dtActivity.Rows(iLoop), "ExceptionDays0", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "ExceptionDays1", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "ExceptionDays2", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "ExceptionDays3", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "ExceptionDays10", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "ExceptionDays20", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "IntimationDays1", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "IntimationDays2", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "IntimationDays3", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "IntimationDays10", strChkValue, strNumValue)
                GetDayApplicability(dtActivity.Rows(iLoop), "IntimationDays20", strChkValue, strNumValue)

                strSomeScript &= "SysAlertConfig_addItem( '" & strChkValue & "', '" & strNumValue & "', " _
                    & " '" & Replace(Trim(dtActivity.Rows(iLoop).Item("ActivityDescr")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtActivity.Rows(iLoop).Item("ActivityGenID")) & "', " _
                    & " '" & Trim(dtActivity.Rows(iLoop).Item("ActivityHCID")) & "', " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "SysAlertConfig_SetIndex(SysAlertConfig_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        Private Sub GetDayApplicability(ByVal drRow As DataRow, ByVal strFldName As String, ByRef sCheckedValue As String, ByRef sNumValue As String)
            If Trim(sCheckedValue) <> "" Then sCheckedValue &= "|"
            If Trim(sNumValue) <> "" Then sNumValue &= "|"
            If Not IsDBNull(drRow.Item(strFldName)) Then
                sCheckedValue &= "1"
                sNumValue &= Format(drRow.Item(strFldName), "0")
            End If
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim i As Integer
            Dim strQry As String

            ' -- Get Form Values to Datatables --------------------------
            If Not GetAlertActivities() Then Exit Sub
            ' ------------------------------------------------------------

            ' -- Server side validations --------------------------------
            '   - None -
            ' ------------------------------------------------------------

            ' == Save DataTable to Database ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            For i = 0 To dtActivity.Rows.Count - 1
                If dtActivity.Rows(i).Item("recDirty") < 1 Then Continue For
                If Val(cboAlertType.SelectedValue) < 50 Then
                    strQry = "Select ActivityGenID From sysAlertConfig " & _
                  " Where AlertType = '" & cboAlertType.SelectedValue & "' " & _
                  "       And ActivityGenID = '" & Trim(dtActivity.Rows(i).Item("ActivityGenID")) & "' " & _
                  "       And ISNULL(ActivityHCID,'') = '" & Trim(dtActivity.Rows(i).Item("ActivityHCID")) & "' "
                Else
                    strQry = "Select ActivityGenID From sysAlertConfig " & _
                  " Where AlertType = '" & cboAlertType.SelectedValue & "' " & _
                  "       And SysActivityID = '" & Trim(dtActivity.Rows(i).Item("ActivityGenID")) & "' " & _
                  "       And ISNULL(ActivityHCID,'') = '" & Trim(dtActivity.Rows(i).Item("ActivityHCID")) & "' "
                End If
              
                ds = CommonFxn.GetData(strQry)

                If ds.Tables(0).Rows.Count < 1 Then
                    If dtActivity.Rows(i).Item("IsSelected") < 1 Then Continue For
                    If Val(cboAlertType.SelectedValue) < 50 Then
                        strQry = "Insert into sysAlertConfig (AlertType, ActivityGenID, ActivityHCID, SeqNo, " & _
                      " ExceptionDays0, ExceptionDays1, ExceptionDays2, ExceptionDays3, ExceptionDays10, ExceptionDays20, " & _
                      " IntimationDays1, IntimationDays2, IntimationDays3, IntimationDays10, IntimationDays20, " & _
                      " recEnable, recDirty, recAddUser, recUser ) " & _
                      " Values( '" & cboAlertType.SelectedValue & "', " & _
                      " " & IIf(Trim(dtActivity.Rows(i).Item("ActivityGenID")) = "", "Null", "'" & Trim(dtActivity.Rows(i).Item("ActivityGenID")) & "'") & ", " & _
                      " " & IIf(Trim(dtActivity.Rows(i).Item("ActivityHCID")) = "", "Null", "'" & Trim(dtActivity.Rows(i).Item("ActivityHCID")) & "'") & ", " & _
                      " " & dtActivity.Rows(i).Item("SeqNo") & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays0")), "Null", dtActivity.Rows(i).Item("ExceptionDays0")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays1")), "Null", dtActivity.Rows(i).Item("ExceptionDays1")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays2")), "Null", dtActivity.Rows(i).Item("ExceptionDays2")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays3")), "Null", dtActivity.Rows(i).Item("ExceptionDays3")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays10")), "Null", dtActivity.Rows(i).Item("ExceptionDays10")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays20")), "Null", dtActivity.Rows(i).Item("ExceptionDays20")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays1")), "Null", dtActivity.Rows(i).Item("IntimationDays1")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays2")), "Null", dtActivity.Rows(i).Item("IntimationDays2")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays3")), "Null", dtActivity.Rows(i).Item("IntimationDays3")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays10")), "Null", dtActivity.Rows(i).Item("IntimationDays10")) & ", " & _
                      " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays20")), "Null", dtActivity.Rows(i).Item("IntimationDays20")) & ", " & _
                      " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not insert Alert Configuration")
                            Exit Sub
                        End If
                    Else
                        strQry = "Insert into sysAlertConfig (AlertType, SysActivityID, ActivityHCID, SeqNo, " & _
                     " ExceptionDays0, ExceptionDays1, ExceptionDays2, ExceptionDays3, ExceptionDays10, ExceptionDays20, " & _
                     " IntimationDays1, IntimationDays2, IntimationDays3, IntimationDays10, IntimationDays20, " & _
                     " recEnable, recDirty, recAddUser, recUser ) " & _
                     " Values( '" & cboAlertType.SelectedValue & "', " & _
                     " " & IIf(Trim(dtActivity.Rows(i).Item("ActivityGenID")) = "", "Null", "'" & Trim(dtActivity.Rows(i).Item("ActivityGenID")) & "'") & ", " & _
                     " " & IIf(Trim(dtActivity.Rows(i).Item("ActivityHCID")) = "", "Null", "'" & Trim(dtActivity.Rows(i).Item("ActivityHCID")) & "'") & ", " & _
                     " " & dtActivity.Rows(i).Item("SeqNo") & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays0")), "Null", dtActivity.Rows(i).Item("ExceptionDays0")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays1")), "Null", dtActivity.Rows(i).Item("ExceptionDays1")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays2")), "Null", dtActivity.Rows(i).Item("ExceptionDays2")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays3")), "Null", dtActivity.Rows(i).Item("ExceptionDays3")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays10")), "Null", dtActivity.Rows(i).Item("ExceptionDays10")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays20")), "Null", dtActivity.Rows(i).Item("ExceptionDays20")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays1")), "Null", dtActivity.Rows(i).Item("IntimationDays1")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays2")), "Null", dtActivity.Rows(i).Item("IntimationDays2")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays3")), "Null", dtActivity.Rows(i).Item("IntimationDays3")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays10")), "Null", dtActivity.Rows(i).Item("IntimationDays10")) & ", " & _
                     " " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays20")), "Null", dtActivity.Rows(i).Item("IntimationDays20")) & ", " & _
                     " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not insert Alert Configuration")
                            Exit Sub
                        End If
                    End If

                  
                Else
                    If dtActivity.Rows(i).Item("IsSelected") > 0 Then   ' Update
                        If Val(cboAlertType.SelectedValue) < 50 Then
                            strQry = "Update sysAlertConfig Set " & _
                                " SeqNo = " & dtActivity.Rows(i).Item("SeqNo") & ", " & _
                                " ExceptionDays0 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays0")), "Null", dtActivity.Rows(i).Item("ExceptionDays0")) & ", " & _
                                " ExceptionDays1 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays1")), "Null", dtActivity.Rows(i).Item("ExceptionDays1")) & ", " & _
                                " ExceptionDays2 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays2")), "Null", dtActivity.Rows(i).Item("ExceptionDays2")) & ", " & _
                                " ExceptionDays3 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays3")), "Null", dtActivity.Rows(i).Item("ExceptionDays3")) & ", " & _
                                " ExceptionDays10 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays10")), "Null", dtActivity.Rows(i).Item("ExceptionDays10")) & ", " & _
                                " ExceptionDays20 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays20")), "Null", dtActivity.Rows(i).Item("ExceptionDays20")) & ", " & _
                                " IntimationDays1 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays1")), "Null", dtActivity.Rows(i).Item("IntimationDays1")) & ", " & _
                                " IntimationDays2 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays2")), "Null", dtActivity.Rows(i).Item("IntimationDays2")) & ", " & _
                                " IntimationDays3 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays3")), "Null", dtActivity.Rows(i).Item("IntimationDays3")) & ", " & _
                                " IntimationDays10 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays10")), "Null", dtActivity.Rows(i).Item("IntimationDays10")) & ", " & _
                                " IntimationDays20 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays20")), "Null", dtActivity.Rows(i).Item("IntimationDays20")) & ", " & _
                                " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                                " Where AlertType = '" & cboAlertType.SelectedValue & "' " & _
                                "       And ActivityGenID = '" & Trim(dtActivity.Rows(i).Item("ActivityGenID")) & "' " & _
                                "       And ISNULL(ActivityHCID,'') = '" & Trim(dtActivity.Rows(i).Item("ActivityHCID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not update Alert Configuration")
                                Exit Sub
                            End If
                        Else
                            strQry = "Update sysAlertConfig Set " & _
                                 " SeqNo = " & dtActivity.Rows(i).Item("SeqNo") & ", " & _
                                 " ExceptionDays0 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays0")), "Null", dtActivity.Rows(i).Item("ExceptionDays0")) & ", " & _
                                 " ExceptionDays1 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays1")), "Null", dtActivity.Rows(i).Item("ExceptionDays1")) & ", " & _
                                 " ExceptionDays2 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays2")), "Null", dtActivity.Rows(i).Item("ExceptionDays2")) & ", " & _
                                 " ExceptionDays3 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays3")), "Null", dtActivity.Rows(i).Item("ExceptionDays3")) & ", " & _
                                 " ExceptionDays10 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays10")), "Null", dtActivity.Rows(i).Item("ExceptionDays10")) & ", " & _
                                 " ExceptionDays20 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("ExceptionDays20")), "Null", dtActivity.Rows(i).Item("ExceptionDays20")) & ", " & _
                                 " IntimationDays1 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays1")), "Null", dtActivity.Rows(i).Item("IntimationDays1")) & ", " & _
                                 " IntimationDays2 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays2")), "Null", dtActivity.Rows(i).Item("IntimationDays2")) & ", " & _
                                 " IntimationDays3 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays3")), "Null", dtActivity.Rows(i).Item("IntimationDays3")) & ", " & _
                                 " IntimationDays10 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays10")), "Null", dtActivity.Rows(i).Item("IntimationDays10")) & ", " & _
                                 " IntimationDays20 = " & IIf(IsDBNull(dtActivity.Rows(i).Item("IntimationDays20")), "Null", dtActivity.Rows(i).Item("IntimationDays20")) & ", " & _
                                 " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                                 " Where AlertType = '" & cboAlertType.SelectedValue & "' " & _
                                 "       And SysActivityID = '" & Trim(dtActivity.Rows(i).Item("ActivityGenID")) & "' " & _
                                 "       And ISNULL(ActivityHCID,'') = '" & Trim(dtActivity.Rows(i).Item("ActivityHCID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not update Alert Configuration")
                                Exit Sub
                            End If

                        End If
                    Else                                                ' Delete
                        If Val(cboAlertType.SelectedValue) < 50 Then

                            strQry = "Delete sysAlertConfig " & _
                                " Where AlertType = '" & cboAlertType.SelectedValue & "' " & _
                                "       And ActivityGenID = '" & Trim(dtActivity.Rows(i).Item("ActivityGenID")) & "' " & _
                                "       And ISNULL(ActivityHCID,'') = '" & Trim(dtActivity.Rows(i).Item("ActivityHCID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not delete Alert Configuration")
                                Exit Sub
                            End If
                        Else
                            strQry = "Delete sysAlertConfig " & _
                             " Where AlertType = '" & cboAlertType.SelectedValue & "' " & _
                             "       And SysActivityID = '" & Trim(dtActivity.Rows(i).Item("ActivityGenID")) & "' " & _
                             "       And ISNULL(ActivityHCID,'') = '" & Trim(dtActivity.Rows(i).Item("ActivityHCID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not delete Alert Configuration")
                                Exit Sub
                            End If
                        End If
                    End If
                End If
            Next

            CommonFxn.ExecuteQuery("COMMIT TRAN")

            cboAlertType_SelectedIndexChanged(sender, e)
        End Sub
        Private Function GetAlertActivities() As Boolean
            Dim i, intRemove As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            strTemp = Trim(Request("hdSysAlertConfig_Save"))
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "|~!")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                If arrVal.Length < 26 Then ReDim Preserve arrVal(25)
                If Trim(arrVal(0)) = "" Then Continue For

                intRemove = Val(arrVal(24))
                If intRemove = 0 And Val(arrVal(2)) + Val(arrVal(4)) + Val(arrVal(6)) + Val(arrVal(8)) + Val(arrVal(10)) + Val(arrVal(12)) + Val(arrVal(14)) + Val(arrVal(16)) + Val(arrVal(18)) + Val(arrVal(20)) + Val(arrVal(22)) = 0 Then intRemove = 1

                dr = dtActivity.Select("ActivityGenID = '" & Trim(arrVal(0)) & "' And ActivityHCID = '" & Trim(arrVal(1)) & "'")
                If dr.Length < 1 Then
                    Ndr = dtActivity.NewRow()
                    Ndr("SeqNo") = i + 1
                    Ndr("ActivityGenID") = Trim(arrVal(0))
                    Ndr("ActivityHCID") = Trim(arrVal(1))
                    Ndr("ActivityDescr") = Trim(arrVal(2))
                    Ndr("IsSelected") = Val(arrVal(3))

                    Ndr("ExceptionDays0") = IIf(Val(arrVal(4)) > 0, Val(arrVal(5)), DBNull.Value)
                    Ndr("ExceptionDays1") = IIf(Val(arrVal(6)) > 0, Val(arrVal(7)), DBNull.Value)
                    Ndr("ExceptionDays2") = IIf(Val(arrVal(8)) > 0, Val(arrVal(9)), DBNull.Value)
                    Ndr("ExceptionDays3") = IIf(Val(arrVal(10)) > 0, Val(arrVal(11)), DBNull.Value)
                    Ndr("ExceptionDays10") = IIf(Val(arrVal(12)) > 0, Val(arrVal(13)), DBNull.Value)
                    Ndr("ExceptionDays20") = IIf(Val(arrVal(14)) > 0, Val(arrVal(15)), DBNull.Value)
                    Ndr("IntimationDays1") = IIf(Val(arrVal(16)) > 0, Val(arrVal(17)), DBNull.Value)
                    Ndr("IntimationDays2") = IIf(Val(arrVal(18)) > 0, Val(arrVal(19)), DBNull.Value)
                    Ndr("IntimationDays3") = IIf(Val(arrVal(20)) > 0, Val(arrVal(21)), DBNull.Value)
                    Ndr("IntimationDays10") = IIf(Val(arrVal(22)) > 0, Val(arrVal(23)), DBNull.Value)
                    Ndr("IntimationDays20") = IIf(Val(arrVal(24)) > 0, Val(arrVal(25)), DBNull.Value)
                    Ndr("recDirty") = 1
                    dtActivity.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SeqNo") = i + 1
                    dr(0).Item("ActivityGenID") = Trim(arrVal(0))
                    dr(0).Item("ActivityHCID") = Trim(arrVal(1))
                    dr(0).Item("ActivityDescr") = Trim(arrVal(2))
                    dr(0).Item("IsSelected") = Val(arrVal(3))

                    dr(0).Item("ExceptionDays0") = IIf(Val(arrVal(4)) > 0, Val(arrVal(5)), DBNull.Value)
                    dr(0).Item("ExceptionDays1") = IIf(Val(arrVal(6)) > 0, Val(arrVal(7)), DBNull.Value)
                    dr(0).Item("ExceptionDays2") = IIf(Val(arrVal(8)) > 0, Val(arrVal(9)), DBNull.Value)
                    dr(0).Item("ExceptionDays3") = IIf(Val(arrVal(10)) > 0, Val(arrVal(11)), DBNull.Value)
                    dr(0).Item("ExceptionDays10") = IIf(Val(arrVal(12)) > 0, Val(arrVal(13)), DBNull.Value)
                    dr(0).Item("ExceptionDays20") = IIf(Val(arrVal(14)) > 0, Val(arrVal(15)), DBNull.Value)
                    dr(0).Item("IntimationDays1") = IIf(Val(arrVal(16)) > 0, Val(arrVal(17)), DBNull.Value)
                    dr(0).Item("IntimationDays2") = IIf(Val(arrVal(18)) > 0, Val(arrVal(19)), DBNull.Value)
                    dr(0).Item("IntimationDays3") = IIf(Val(arrVal(20)) > 0, Val(arrVal(21)), DBNull.Value)
                    dr(0).Item("IntimationDays10") = IIf(Val(arrVal(22)) > 0, Val(arrVal(23)), DBNull.Value)
                    dr(0).Item("IntimationDays20") = IIf(Val(arrVal(24)) > 0, Val(arrVal(25)), DBNull.Value)
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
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

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SysAlertConfig,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('SYSALERTCONFIG', SysAlertConfig, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ---------------------------------------------------------------------- 

            '' ---- System Alert Configuration -------------------------------------
            sbScript.Append(BuildClientSideScript_SysAlertConfig())
            '' ---------------------------------------------------------------------- 

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() { " & vbNewLine)
            If Not Page.IsPostBack And intOpenMode = 0 Then
                sbScript.Append("   jsSetWindowPosition(780, 560, true);" & vbNewLine)
            End If
            sbScript.Append("}	 " & vbNewLine)
            '' ----------------------------------------------------------------------


            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
