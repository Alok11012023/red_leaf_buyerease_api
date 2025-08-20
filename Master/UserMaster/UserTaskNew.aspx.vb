Imports System.Collections.Generic

Namespace BuyerEaseBH

    Partial Class UserTaskNew
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset, dsAssoInfo, dsTemp As DataSet
        Public dtDtl, dtOption, dtCo, dtUser As New DataTable
        Public blnTaskToDo As Boolean
        Public strOptionID, strpRowID, strUserID, strUserName, strProfile, strAuditLog, strUserCombo, strTaskList As String
        Public intMode, intDtFormat, intCloseMe As Integer
        Public blnRefresh, blnAdd, blnDelete As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(UserTaskNew))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strUserID = Trim(Request("UserID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(Request("hidsub")) <> "" Then strTaskList = Trim(Request("hidsub"))

            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001"), 2, IIf(CommonFxn.User.IsAdmin, 2, 0))
           
            If Not Page.IsPostBack Then
                strTaskList = strpRowID
            End If
            If Not LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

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
            strSql = " Select ut.pRowID, ut.CatgID, ISNulL(Sys.MainDescr,'') As CatgDescr, " & _
                " ISNULL(ut.CustomerID,'') As CustomerID, ISNULL((Case When Cust.DisplayName = '' Then Cust.Name Else Cust.DisplayName End),'InHouse') AS Customer, " & _
                " ISNULL(ut.DepID,'') As DepartmentID, ISNULL(gdDept.MainDescr,'') AS Department, " & _
                " ISNULL(ut.TaskID,'') As TaskID, ISNULL(gdAct.MainDescr,'') As TaskTitle, ut.TaskDescr, ut.UserID, us.UserName, ut.recEnable, " & _
                " ISNULL(ul.UserName,'') As recUserName, " & _
                " ut.StartDt As StartDate, ut.DueDate As TargetDate, ut.Completedt As CompletionDate,  " & _
                " ISNULL(ut.StartTime,'') As StartTime, ISNULL(ut.TargetTime,'') As TargetTime, ISNULL(ut.CompletedTime,'') As CompletionTime, " & _
                " " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ut.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ut.recAddDt) recAddDt " & _
                " " & _
                " From UserTaskDtl ut " & _
                " Inner Join GenMst gdAct On gdAct.pGenRowID = ut.TaskID AND gdAct.GenID = '045'" & _
                " Left Join sysdata22 sys on sys.GenID='99' And sys.MainID = ut.CatgID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = ut.CustomerID" & _
                " Left Join AssoDepartment AssoDept On AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = ut.DepID" & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID" & _
                " Left Join UserMaster ul On ul.pUserID = ut.recUser " & _
                " Left Join UserMaster us On us.pUserID = ut.UserID " & _
                " Where ut.pRowID in ('" & Replace(strTaskList, ",", "','") & "') And ut.TaskID is not null " & _
                " " & _
                "                       " & Chr(253) & "                    " & _
                " " & _
                " Select UserName, pUserID " & _
                " From UserMaster " & _
                " Where recEnable = 1 " & _
                " " & IIf(Not CommonFxn.GetOption("301090023") AndAlso Not CommonFxn.User.IsAdmin, " And pUserID = '" & CommonFxn.User.ID & "'", "") & _
                " Order By UserName"
            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)
            dtUser = Dataset.Tables(1)
            strUserCombo = ""
            For intLoop = 0 To dtUser.Rows.Count - 1
                strUserCombo &= IIf(Trim(strUserCombo) = "", "", "|") _
                    & Trim(dtUser.Rows(intLoop).Item("UserName")) & "~" & Trim(dtUser.Rows(intLoop).Item("pUserID"))
            Next
            ' ==============================================
            If Dataset.Tables(0).Rows.Count < 1 Then        ' Add Mode

                ' ==== Get User Details ========================
                Dim strTempName As String = ""
                If Not Page.IsPostBack Then
                    strpRowID = ""
                    drow = dtDtl.NewRow()
                    drow.Item("pRowID") = "New1"
                    drow.Item("CatgID") = ""
                    drow.Item("TaskID") = ""
                    drow.Item("TaskTitle") = ""
                    drow.Item("recEnable") = 1
                    drow.Item("TaskDescr") = ""
                    drow.Item("CustomerID") = ""
                    drow.Item("Customer") = ""
                    drow.Item("DepartmentID") = ""
                    drow.Item("Department") = ""
                    drow.Item("UserID") = CommonFxn.User.ID
                    drow.Item("UserName") = CommonFxn.User.Name
                    drow.Item("StartTime") = ""
                    drow.Item("TargetTime") = ""
                    drow.Item("CompletionTime") = ""
                    drow.Item("StartDate") = Format(Now, "dd-MMM-yyyy")
                    drow.Item("TargetDate") = Format(Now, "dd-MMM-yyyy")
                    drow.Item("CompletionDate") = Format(Now, "dd-MMM-yyyy")
                    drow.Item("recDt") = Format(Now, "dd-MMM-yyyy")
                    drow.Item("recAddDt") = Format(Now, "dd-MMM-yyyy")
                    drow.Item("recUserName") = CommonFxn.User.Name
                    dtDtl.Rows.Add(drow)
                End If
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

            cboCategory.Enabled = intMode > 0 And cboCategory.Items.Count > 1
            Return True
        End Function

        <System.Web.Services.WebMethod()> _
        <System.Web.Script.Services.ScriptMethod()> _
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetTaskList(ByVal prefix As String) As String()
            Dim CommonFxn As CommonLayer.Common
            Dim Task As New List(Of String)()
            Dim strQry As String = String.Empty
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            strQry = "Select MainDescr, pGenRowID From GenMst Where GenID = '045' And numVal8 = 1 And recEnable = 1 And MainDescr Like '%" & prefix & "%' "
            dsTemp = CommonFxn.GetData(strQry)
            For Each dataRow As DataRow In dsTemp.Tables(0).Rows
                Task.Add(String.Format("{0}|{1}", dataRow("MainDescr"), dataRow("pGenRowID")))
            Next
            Return Task.ToArray()
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetDepartmentCount(ByVal CustomerID As String) As String
            Dim CommonFxn As CommonLayer.Common
            Dim strQry As String = String.Empty
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            strQry = "Select Count(pRowID) As dep From AssoDepartment Where AssoID = '" & CustomerID & "'"
            dsTemp = CommonFxn.GetData(strQry)
            If Not dsTemp Is Nothing AndAlso dsTemp.Tables.Count > 0 AndAlso dsTemp.Tables(0).Rows.Count > 0 Then
                Return CInt(dsTemp.Tables(0).Rows(0).Item("dep"))
            End If
            Return 0
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim Qry As String
            Dim blnHdrDirty As Boolean

            ' -- Get Form Values to Datatables ---------------------------
            blnHdrDirty = GetUserTask()
            ' ------------------------------------------------------------

            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Task Information --------------------------------
            If blnHdrDirty Then
                For i = 0 To dtDtl.Rows.Count - 1

                    If Trim(dtDtl.Rows(i).Item("pRowID")) = "" Then
                        strpRowID = CommonFxn.GenerateNewID("UserTaskDtl")

                        'Inserting the Data
                        Qry = "Insert into UserTaskDtl ( pRowID, LocID, CatgID, DueDate, TaskID, TaskDescr, StartDt, Completedt, CustomerID, DepID, " & _
                            " StartTime, CompletedTime, TargetTime, UserID, recAddUser, recAddDt, recDt, recDirty, recEnable, recUser ) " & _
                            " Values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & cboCategory.SelectedValue & "' , " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("TargetDate"))) & ", " & _
                            " '" & Trim(dtDtl.Rows(i).Item("TaskID")) & "', " & _
                            " '" & Replace(dtDtl.Rows(i).Item("TaskDescr"), "'", "''") & "', " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("StartDate"))) & ", " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("CompletionDate"))) & ", " & _
                            " " & IIf(Trim(dtDtl.Rows(i).Item("CustomerID")) = "", "NULL", "'" & Trim(dtDtl.Rows(i).Item("CustomerID")) & "'") & ", " & _
                            " " & IIf(Trim(dtDtl.Rows(i).Item("DepartmentID")) = "", "NULL", "'" & Trim(dtDtl.Rows(i).Item("DepartmentID")) & "'") & ", " & _
                            " '" & Trim(dtDtl.Rows(i).Item("StartTime")) & "'," & _
                            " '" & Trim(dtDtl.Rows(i).Item("CompletionTime")) & "'," & _
                            " '" & Trim(dtDtl.Rows(i).Item("TargetTime")) & "'," & _
                            " '" & Trim(dtDtl.Rows(i).Item("UserID")) & "', " & _
                            " '" & CommonFxn.User.ID & "', " & _
                            " getdate(), getdate(), 1, 1, '" & CommonFxn.User.ID & "' ) "
                        If CommonFxn.ExecuteQuery(Qry, strpRowID, "Insertion of User Task information", "UserTaskDtl") < 0 Then
                            strpRowID = ""
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not insert UserTask record!")
                            Exit Sub
                        End If
                        strTaskList = strTaskList & IIf(Trim(strTaskList) <> "", ",", "") & strpRowID
                    ElseIf Val(dtDtl.Rows(i).Item("recEnable")) = 1 Then
                        Qry = " Update UserTaskDtl Set " & _
                            " TaskID = '" & Trim(dtDtl.Rows(i).Item("TaskID")) & "', " & _
                            " CatgID = '" & cboCategory.SelectedValue & "', " & _
                            " TaskDescr = '" & Replace(dtDtl.Rows(i).Item("TaskDescr"), "'", "''") & "'," & _
                            " DueDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("TargetDate"))) & ", " & _
                            " CompleteDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("CompletionDate"))) & ", " & _
                            " StartDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("StartDate"))) & ", " & _
                            " StartTime = '" & Trim(dtDtl.Rows(i).Item("StartTime")) & "'," & _
                            " TargetTime = '" & Trim(dtDtl.Rows(i).Item("TargetTime")) & "'," & _
                            " CompletedTime = '" & Trim(dtDtl.Rows(i).Item("CompletionTime")) & "'," & _
                            " UserID = '" & Trim(dtDtl.Rows(i).Item("UserID")) & "'," & _
                            " CustomerID = " & IIf(Trim(dtDtl.Rows(i).Item("CustomerID")) = "", "NULL", "'" & Trim(dtDtl.Rows(i).Item("CustomerID")) & "'") & ", " & _
                            " DepID = " & IIf(Trim(dtDtl.Rows(i).Item("DepartmentID")) = "", "NULL", "'" & Trim(dtDtl.Rows(i).Item("DepartmentID")) & "'") & ", " & _
                            " recDirty = 1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & Trim(dtDtl.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(Qry, strpRowID, "Updation of User Task information", "UserTaskDtl") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not update UserTask record!")
                            Exit Sub
                        End If
                    Else
                        Qry = " Delete UserTaskDtl Where pRowID = '" & Trim(dtDtl.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(Qry, strpRowID, "Updation of User Task information", "UserTaskDtl") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not update UserTask record!")
                            Exit Sub
                        End If
                    End If
                Next
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            ' ===========================================================================================================
            LoadData()
            intCloseMe = 0
            blnRefresh = True
            ErrorCode2Msg("")
        End Sub
        Private Function GetUserTask() As Boolean
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim i As Integer
            Dim blnDtlDirty As Boolean

            'Updating the DataTable
            strTemp = Trim(Request("hdUserTask_Save"))
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                If arrVal.Length < 15 Then ReDim Preserve arrVal(14)
                dr = dtDtl.Select("pRowID = '" & arrVal(0) & "'")
                If dr.Length = 0 Then
                    Ndr = dtDtl.NewRow()

                    Ndr("pRowID") = ""
                    Ndr("TaskID") = Trim(arrVal(1))
                    Ndr("TaskTitle") = Trim(arrVal(2))
                    Ndr("TaskDescr") = Trim(arrVal(3))
                    Ndr("CustomerID") = Trim(arrVal(4))
                    Ndr("Customer") = Trim(arrVal(5))
                    Ndr("DepartmentID") = Trim(arrVal(6))
                    Ndr("Department") = Trim(arrVal(7))
                    Ndr("StartTime") = Trim(arrVal(8))
                    Ndr("StartDate") = IIf(Trim(arrVal(9)) = "", DBNull.Value, Trim(arrVal(9)))
                    Ndr("TargetTime") = Trim(arrVal(10))
                    Ndr("TargetDate") = IIf(Trim(arrVal(11)) = "", DBNull.Value, Trim(arrVal(11)))
                    Ndr("CompletionTime") = Trim(arrVal(12))
                    Ndr("CompletionDate") = IIf(Trim(arrVal(13)) = "", DBNull.Value, Trim(arrVal(13)))
                    Ndr("UserID") = Trim(arrVal(14))
                    'Ndr("DueDate") = DBNull.Value
                    Ndr("recEnable") = 1

                    dtDtl.Rows.Add(Ndr)
                    'blnDtlDirty = FrontObject.SetValueToDataRow(Ndr, "DueDate", Trim(Request("hdDueDate")), blnDtlDirty, "D")
                    blnDtlDirty = True
                Else
                    dr(0).Item("TaskID") = Trim(arrVal(1))
                    dr(0).Item("TaskDescr") = Trim(arrVal(3))
                    dr(0).Item("CustomerID") = Trim(arrVal(4))
                    dr(0).Item("DepartmentID") = Trim(arrVal(6))
                    dr(0).Item("StartTime") = Trim(arrVal(8))
                    dr(0).Item("StartDate") = IIf(Trim(arrVal(9)) = "", DBNull.Value, Trim(arrVal(9)))
                    dr(0).Item("TargetTime") = Trim(arrVal(10))
                    dr(0).Item("TargetDate") = IIf(Trim(arrVal(11)) = "", DBNull.Value, Trim(arrVal(11)))
                    dr(0).Item("CompletionTime") = Trim(arrVal(12))
                    dr(0).Item("CompletionDate") = IIf(Trim(arrVal(13)) = "", DBNull.Value, Trim(arrVal(13)))
                    dr(0).Item("UserID") = Trim(arrVal(14))
                    dr(0).Item("recEnable") = Val(arrVal(15))
                    'blnDtlDirty = FrontObject.SetValueToDataRow(dr(0), "DueDate", Trim(Request("hdDueDate")), blnDtlDirty, "D")
                    blnDtlDirty = True
                End If
            Next
            Return blnDtlDirty
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_AddTask() As String

            Dim strSomeScript, strPRowID, strAssoID, strAssoName, strEffectiveDate, strRate As String

            strSomeScript = "" : strPRowID = "" : strAssoID = "" : strEffectiveDate = "" : strRate = "" : strAssoName = ""

            '' ---------- Initialize JS --------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("UserTaskNewJS", "UserTaskNew.js")
            '' ---------------------------------------------------------------------------------------------

            strSomeScript &= "UserTask_setVars('" & strOptionID & "', " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ", '" & strUserCombo & "','" & CommonFxn.User.ID & "'); " & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            For i = 0 To dtDtl.Rows.Count - 1
                If Val(dtDtl.Rows(i).Item("recEnable")) < 1 Then Continue For
                strSomeScript &= "UserTask_addItem(" & _
                    "'" & Trim(dtDtl.Rows(i).Item("pRowID")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("TaskID")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("TaskTitle")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("TaskDescr")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("CustomerID")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("Customer")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("DepartmentID")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("Department")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("UserID")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("StartTime")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("CompletionTime")) & "'," & _
                    "'" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("StartDate")) & "'," & _
                    "'" & Trim(dtDtl.Rows(i).Item("TargetTime")) & "'," & _
                    "'" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("TargetDate")) & "'," & _
                    "'" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("CompletionDate")) & "'" & _
                    "); " & vbNewLine
            Next

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            '' ----- Register AJAX --------------------------------------
            'sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            'sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.UserTaskNew,BuyerEaseBH.ashx'></script>" & vbNewLine)
            '' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            'Page.ClientScript.RegisterClientScriptInclude("JQuery1.10JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/jquery-1.10.2.js")
            'Page.ClientScript.RegisterClientScriptInclude("JQueryUI", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/jquery-ui.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('USERTASKNEW', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------


            sbScript.Append(BuildClientSideScript_AddTask())

            ' ---- On Page Load -----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Page.IsPostBack Then
                sbScript.Append("var oObj, oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("if(oForm != null) {" & vbNewLine)
                sbScript.Append("   oObj = GetParentObjectByID('btnPageReload');" & vbNewLine)
                sbScript.Append("   if(oObj != null) oObj.click();" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            'sbScript.Append("   $(document).ready(function () { " & vbNewLine)
            'sbScript.Append("   SearchVendor();" & vbNewLine)
            'sbScript.Append("   });   function SearchVendor() {" & vbNewLine)
            ' '' sbScript.Append("   $('.autosuggest').autocomplete({" & vbNewLine)
            'sbScript.Append("   $('#txtUserTask_TaskDescr_1').autocomplete({" & vbNewLine)
            'sbScript.Append("   source: function (request, response) {" & vbNewLine)
            'sbScript.Append("  $.ajax({" & vbNewLine)
            'sbScript.Append("    url: '../Sampling/WebService.asmx/GetVendor'," & vbNewLine)
            'sbScript.Append("    data: ""{'prefix':'"" + document.getElementById('hdVendor').value + ""'}"", " & vbNewLine)
            'sbScript.Append("    dataType: 'json', " & vbNewLine)
            'sbScript.Append("    type: 'POST'," & vbNewLine)
            'sbScript.Append("    contentType: 'application/json; charset=utf-8'," & vbNewLine)
            'sbScript.Append("    success: function (data) { " & vbNewLine)
            'sbScript.Append("    response($.map(data.d, function (item) {" & vbNewLine)
            'sbScript.Append("    return {" & vbNewLine)
            'sbScript.Append("    label: item.split('|')[0]," & vbNewLine)
            'sbScript.Append("    val: item.split('|')[1]" & vbNewLine)
            'sbScript.Append("          }" & vbNewLine)
            'sbScript.Append("      }))" & vbNewLine)
            'sbScript.Append("    }," & vbNewLine)
            'sbScript.Append("    error: function (response) {" & vbNewLine)
            'sbScript.Append("    alert(response.responseText);" & vbNewLine)
            'sbScript.Append("    }," & vbNewLine)
            'sbScript.Append("   failure: function (response) {" & vbNewLine)
            'sbScript.Append("   alert(response.responseText); " & vbNewLine)
            'sbScript.Append("        } " & vbNewLine)
            'sbScript.Append("     }); " & vbNewLine)
            'sbScript.Append("   }," & vbNewLine)
            'sbScript.Append("    select: function (e, i) {" & vbNewLine)
            'sbScript.Append("   $('#hdVendorID').val(i.item.val);" & vbNewLine)
            ' ''sbScript.Append("   $('#hdVendor').val(i.item.label);" & vbNewLine)
            'sbScript.Append("  }, " & vbNewLine)
            'sbScript.Append("  minLength: 1" & vbNewLine)
            'sbScript.Append("  }) " & vbNewLine)
            'sbScript.Append("  }; " & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
