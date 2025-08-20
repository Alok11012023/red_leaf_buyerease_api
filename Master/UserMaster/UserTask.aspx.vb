Namespace BuyerEaseBH

    Partial Class UserTask
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset, dsAssoInfo, dsTemp As DataSet
        Public dtDtl, dtOption, dtCo As New DataTable
        Public blnTaskToDo As Boolean
        Public strOptionID, strpRowID, strUserID, strUserName, strProfile, strAuditLog, strCatgID As String
        Public intMode, intDtFormat, intCloseMe As Integer
        Public blnRefresh As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(UserTask))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strCatgID = Trim(Request("CatgID"))
            strpRowID = Trim(Request("pRowID"))
            strUserID = Trim(Request("UserID"))
            blnTaskToDo = CommonFxn.GetOption("900086000") '''' Added by vinay Rai for requirment of Indian_Inc
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(Request("hidsub")) <> "" Then strpRowID = Trim(Request("hidsub"))

            ' -- Retrieve & Validate User Name ----------------------------------
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            If Trim(strUserID) = "" Or intMode = 0 Then
                strUserID = CommonFxn.User.ID
                intMode = 2
            End If
            strUserName = FrontObject.RetrieveInfo("UserMaster", "pUserID = '" & strUserID & "' ", "UserName")
            If Trim(strUserName) = "" Then Response.Redirect(CommonFxn.GErrorPage)
            ' -------------------------------------------------------------------


            If Not LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the Task No. " & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(0).Item("pRowID"), 3) & Chr(34) & "')")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the Task No. " & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(0).Item("pRowID"), 3) & Chr(34) & "')")

            Me.Title = "Task Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strSql As String
            Dim drow As DataRow

            ' ==== Get User Details ========================
            strSql = " Select UST.pRowID, UST.CatgID,  ISNulL(Sys.MainDescr,'') As CatgDescr, " & _
                " UST.DueDate, UST.TaskTitle, UST.TaskDescr, UST.Completedt, UST.UserID, Us.UserName, UST.recEnable, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",UST.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",UST.recAddDt) recAddDt, " & _
                " ISNULL(ul.UserName,'') As recUserName " & _
                " From UserTaskDtl UST " & _
                " Left Join sysdata22 sys on sys.GenID='99' And sys.MainID = UST.CatgID " & _
                " Left outer join UserMaster ul On ul.pUserID = UST.recUser " & _
                " Left join UserMaster us On us.pUserID = UST.UserID " & _
                " Where UST.pRowID = '" & strpRowID & "' "
            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)

            ' ==============================================
            If Dataset.Tables(0).Rows.Count < 1 Then        ' Add Mode
                ' ==== Get User Details ========================
                Dim strTempName As String = ""
                If blnTaskToDo And CommonFxn.User.IsAdmin Then
                    Try
                    strSql = " Select UserName,* from UserMaster where pUserID='" & Trim(strUserID) & "' "
                    dsTemp = CommonFxn.GetData(strSql)
                        strTempName = dsTemp.Tables(0).Rows(0)(0)
                    Catch ex As Exception
                    End Try
                End If
                strpRowID = ""
                drow = dtDtl.NewRow()
                drow.Item("pRowID") = strpRowID
                drow.Item("CatgID") = strCatgID
                drow.Item("CatgDescr") = ""
                drow.Item("TaskTitle") = ""
                drow.Item("recEnable") = 1
                drow.Item("TaskDescr") = ""
                drow.Item("Completedt") = DBNull.Value
                drow.Item("UserID") = IIf(blnTaskToDo And CommonFxn.User.IsAdmin, strUserID, CommonFxn.User.ID)
                drow.Item("UserName") = IIf(blnTaskToDo And CommonFxn.User.IsAdmin, strTempName, CommonFxn.User.Name)
                drow.Item("DueDate") = Format(Now, "dd-MMM-yyyy")
                drow.Item("recDt") = Format(Now, "dd-MMM-yyyy")
                drow.Item("recAddDt") = Format(Now, "dd-MMM-yyyy")
                drow.Item("recUserName") = CommonFxn.User.Name
                dtDtl.Rows.Add(drow)
            Else
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtDtl.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtDtl.Rows(0).Item("recAddDt") < dtDtl.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtDtl.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtDtl.Rows(0).Item("recUserName"))
            End If
            ' ----------------------------------------------

            If Not Page.IsPostBack Then
                FrontObject.FillGenDef(cboCategory, "048")
                FrontObject.FindDropDown(cboCategory, Trim(dtDtl.Rows(0).Item("CatgID")))
            End If
            '-----------------------------------------

            btnUpdate.Visible = intMode > 0
            btnDelete.Visible = intMode > 0 And strpRowID <> ""
            btnCancel.Visible = intMode > 0 And strpRowID <> "" And dtDtl.Rows(0).Item("recEnable") > 0
            btnRework.Visible = Trim(strpRowID) <> "" And dtDtl.Rows(0).Item("recEnable") = 0

            cboCategory.Enabled = intMode > 0 And cboCategory.Items.Count > 1
            Return True
        End Function
#End Region
     
#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim Qry As String
            Dim blnHdrDirty As Boolean

            ' -- Get Form Values to Datatables ---------------------------
            blnHdrDirty = GetFormValuesToDataTables()
            ' ------------------------------------------------------------

            ' -- Server side Validations ---------------------------------
            Qry = " Select TaskTitle from UserTaskDtl" & _
               " Where pRowID <> '" & strpRowID & "' " & _
               "    And CatgID = '" & dtDtl.Rows(0).Item("CatgID") & "' " & _
               "    And UserID = '" & CommonFxn.User.ID & "' " & _
               "    And TaskTitle = '" & dtDtl.Rows(0).Item("TaskTitle") & "' " & _
               "    And DueDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("DueDate"))) & " "

            ' Load old version data only
            Qry &= " And TaskID IS NULL "
            Dataset = CommonFxn.GetData(Qry)
            If Dataset.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Task already Define for the Same Category and Due Date")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Header Information --------------------------------
            If blnHdrDirty Then
                If Trim(strpRowID) = "" Then
                    strpRowID = CommonFxn.GenerateNewID("UserTaskDtl")

                    'Inserting the Data
                    Qry = "Insert into UserTaskDtl ( pRowID, LocID, CatgID, DueDate, TaskTitle, TaskDescr, " & _
                        " Completedt, UserID, recAddUser, recAddDt,  " & _
                        " recDt, recDirty, recEnable, recUser ) " & _
                        " Values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(dtDtl.Rows(0).Item("CatgID")) & "' , " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("DueDate"))) & ", " & _
                        " '" & Trim(dtDtl.Rows(0).Item("TaskTitle")) & "', " & _
                        " '" & Replace(dtDtl.Rows(0).Item("TaskDescr"), "'", "''") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("CompleteDt"))) & ", " & _
                        " '" & Trim(dtDtl.Rows(0).Item("UserID")) & "', " & _
                        " '" & CommonFxn.User.ID & "', " & _
                        " getdate(), getdate(), 1, 1, '" & CommonFxn.User.ID & "' ) "
                    If CommonFxn.ExecuteQuery(Qry, strpRowID, "Insertion of User Task information", "UserTaskDtl") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert UserTask record!")
                        Exit Sub
                    End If
                Else
                    Qry = " Update UserTaskDtl Set TaskTitle = '" & Trim(dtDtl.Rows(0).Item("TaskTitle")) & "', " & _
                        " CatgID = '" & Trim(dtDtl.Rows(0).Item("CatgID")) & "' , " & _
                        " TaskDescr = '" & Replace(dtDtl.Rows(0).Item("TaskDescr"), "'", "''") & "'," & _
                        " DueDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("DueDate"))) & ", " & _
                        " CompleteDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("Completedt"))) & ", " & _
                        " UserID = '" & Trim(dtDtl.Rows(0).Item("UserID")) & "'," & _
                        " recDirty = 1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(Qry, strpRowID, "Updation of User Task information", "UserTaskDtl") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update UserTask record!")
                        Exit Sub
                    End If
                End If
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            ' ===========================================================================================================
            LoadData()
            intCloseMe = 0
            blnRefresh = True
            ErrorCode2Msg("")
        End Sub
        Private Function GetFormValuesToDataTables() As Boolean
            Dim blnAddrDirty As Boolean

            ' -- Get Header Information ----------------------------------
            blnAddrDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "CatgID", cboCategory.SelectedValue, blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "DueDate", Request("txtDueDate"), blnAddrDirty, "D")
            blnAddrDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "TaskTitle", Trim(Request("txtTaskTitle")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "TaskDescr", Trim(Request("txtTaskDescr")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "Completedt", Request("txtCompleteDate"), blnAddrDirty, "D")
            blnAddrDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "UserID", Trim(Request("hdID")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "UserName", Trim(Request("hdText")), blnAddrDirty)

            GetFormValuesToDataTables = blnAddrDirty
            ' --------------------------------------------------------------------
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Update Status "
        Private Sub btnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick, btnCancel.ServerClick
            Dim strQry As String

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            strQry = " Update UserTaskDtl Set recEnable = " & IIf(UCase(sender.id) = "BTNCANCEL", "0", "1") & ", " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strpRowID & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update User Task Status!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            intCloseMe = IIf(InStr("--BTNCANCEL", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadData()
            blnRefresh = True
        End Sub
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strQry As String
            strQry = "Delete From UserTaskDtl Where pRowID = '" & Trim(strpRowID) & "' "
            CommonFxn.ExecuteQuery(strQry)
            intCloseMe = 0
            blnRefresh = True
        End Sub

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.UserTask,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('USERTASK', UserTask, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------

            '' ----------------------------------------------------------------------

            '' ---- Validate Selection ----------------------------------------------

            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
