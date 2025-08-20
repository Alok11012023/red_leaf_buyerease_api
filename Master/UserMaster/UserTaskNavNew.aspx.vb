Namespace BuyerEaseBH

    Partial Class UserTaskNavNew
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public dtUsers As DataTable
        Public blnDelete As Boolean
        Public strOptionID, strpRowID, strUserID, strUserName, strAsOnDate, strRemoveStatus, sValue, arrParamString(), strParamString, strParamText As String
        Public intPageSize, intSelectedPage, intTotalPages, intMode, intDtFormat, intLoadUserSelection As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(UserTaskNavNew))

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strUserID = Trim(Request("UserID"))
            strParamString = Trim(Request("ParamInfo"))
            intLoadUserSelection = Val(Request("LoadUserSelection"))
            strAsOnDate = Trim(Request("dt1"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Trim(strAsOnDate) = "" Then strAsOnDate = Trim(Request("dtVal"))
            If Trim(strAsOnDate) = "" Then strAsOnDate = CommonFxn.DateCheck.DateToString(Now)

            ' -- Check user right ----------------------------------
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001"), 2, 0)
            blnDelete = CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "021")

            ' -- Advance Search String -------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("TaskToDoAdv", strParamText)
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            ' --------------------------------------------------------------
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next
            '--------------------------------------------------------------
            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            If Not Page.IsPostBack Then btnSearchGo_ServerClick(sender, e)
            FillUserList()

            Me.Title = " Task Details "
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

        Private Sub FillUserList()
            Dim strQrys As String

            ' --- Load User List ----------------------------------------------
            strQrys = " Select ut.pRowID, ut.CatgID,  IsNull(Sys.MainDescr,'') As CatgDescr, " & _
                " ISNULL(ut.CustomerID,'') As CustomerID, ISNULL((Case When Cust.DisplayName = '' Then Cust.Name Else Cust.DisplayName End),'InHouse') AS Customer, " & _
                " ISNULL(ut.DepID,'') AS DepartmentID, ISNULL(gdDept.MainDescr,'') AS Department, ut.TaskID, ISNULL(gdAct.MainDescr,'') As TaskTitle," & _
                " ut.StartDt, ut.DueDate, ut.TaskDescr, ut.Completedt, ut.UserID, Us.UserName, " & _
                " DateDiff(day, ut.DueDate, " & CommonFxn.DateCheck.GetStr2DateToSave(strAsOnDate) & ") As DaysOverdue, " & _
                " ISNULL(ut.StartTime,'') As StartTime, ISNULL(ut.TargetTime,'') As TargetTime, ISNULL(ut.CompletedTime,'') As CompletedTime, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ut.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ut.recAddDt) recAddDt, ut.recEnable, " & _
                " ISNULL(ul.UserName,'') As recUserName " & _
                " From UserTaskDtl ut " & _
                " Inner Join GenMst gdAct On gdAct.pGenRowID = ut.TaskID AND gdAct.GenID = '045'" & _
                " Left Join GenMst sys on sys.GenID = '048' And sys.pGenRowID = ut.CatgID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = ut.CustomerID" & _
                " Left Join AssoDepartment AssoDept On AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = ut.DepID" & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID" & _
                " Left Join UserMaster ul On ul.pUserID = ut.recUser " & _
                " Left join UserMaster us On us.pUserID = ut.UserID " & _
                " Where 1=1 And ut.TaskID is not null "

            ' --- Catergory ----------------------------------------------------
            Select Case Val(arrParamString(25))
                Case 99             ' All
                    ' DO Nothing            
                Case Else
                    If Trim(arrParamString(25)) <> "" Then strQrys &= " And ut.CatgID = '" & Trim(arrParamString(25)) & "' "
            End Select

            ' --- Search -------------------------------------------------------
            If Trim(txtSearch.Value) <> "" Then
                strQrys &= " And ( ut.TaskTitle like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or ut.TaskDescr like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or Us.UserName like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or Sys.MainDescr like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%') "
            End If

            ' --- Period -------------------------------------------------------
            If (Val(arrParamString(24)) = 1) Then
                strQrys &= " And ut.StartDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    " And DateAdd(d, -1, ut.StartDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "
            End If

            ' -- Right Side Selection Criteria -----------------------
            strQrys &= FrontObject.GetMultiSelectionHelp("ut.CustomerID", arrParamString(81))              ' Customer
            strQrys &= FrontObject.GetMultiSelectionHelp("ut.DepartmentID", arrParamString(82))            ' Department
            strQrys &= FrontObject.GetMultiSelectionHelp("ut.TaskID", arrParamString(83))                  ' Task
            strQrys &= FrontObject.GetMultiSelectionHelp("ut.UserID", arrParamString(84))                  ' User

            strQrys &= " Order By ut.StartDt desc, ut.pRowID"

            ' -----------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQrys)
            dtUsers = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages ----------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtUsers.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------------
        End Sub
#End Region

#Region " Delete, Disable, Enable "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String

            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")

                If intJobDone >= 0 Then
                    strQry = "Delete From UserTaskDtl Where pRowID = '" & arrChk(0) & "' "
                    intJobDone = CommonFxn.ExecuteQuery(strQry)
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone >= 0, 1, 0) & "`" & arrChk(1)
            Next
            FillUserList()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.UserTaskNavNew,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('USERTASKNAVNEW', UserTaskNavNew, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ''-----------BulkAction-----------------------------------------------------------
            sbScript.Append("function BulkAction() {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemove_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemove_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE task.'); return; }" & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to Delete the selected task(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ''-----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(screen.availWidth - 40, screen.availHeight - 100, true);" & vbNewLine)
            End If

            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
