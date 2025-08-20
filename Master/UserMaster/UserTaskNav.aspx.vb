Namespace BuyerEaseBH

    Partial Class UserTaskNav
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public dtUsers As DataTable
        Public blnTaskToDo As Boolean
        Public strOptionID, strpRowID, strUserID, strUserName, strAsOnDate, strRemoveStatus As String
        Public intPageSize, intSelectedPage, intTotalPages, intMode, intDtFormat As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(UserTaskNav))

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strUserID = Trim(Request("UserID"))

            strAsOnDate = Trim(Request("dt1"))
            blnTaskToDo = CommonFxn.GetOption("900086000") '''' Added by vinay Rai for requirment of Indian_Inc
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)


            If Trim(strAsOnDate) = "" Then strAsOnDate = Trim(Request("dtVal"))
            If Trim(strAsOnDate) = "" Then strAsOnDate = CommonFxn.DateCheck.DateToString(Now)
            ' -- Retrieve & Validate User Name ----------------------------------
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            If Trim(strUserID) = "" Or intMode = 0 Then
                strUserID = CommonFxn.User.ID
                intMode = 2
            End If
            strUserName = FrontObject.RetrieveInfo("UserMaster", "pUserID = '" & strUserID & "' ", "UserName")
            If Trim(strUserName) = "" Then Response.Redirect(CommonFxn.GErrorPage)
            ' -------------------------------------------------------------------

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            If Not Page.IsPostBack Then
                FrontObject.FillGenDef(cboCategory, "048", "", "", "[ALL]")
                FrontObject.FillDropDown(cboStatus, "Pending~1|Overdue~2|Complete~3|Cancel~4|All~5")
            End If
            FillUserList()
            ''btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected Task?')")
            Me.Title = " Task Details of " & Trim(strUserName)
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub cboCategory_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick, cboCategory.SelectedIndexChanged, cboStatus.SelectedIndexChanged
            intSelectedPage = 0
        End Sub
        Private Sub FillUserList(Optional ByVal strUserRange As String = "")
            Dim strQrys As String

            ' --- Load User List ----------------------------------------------
            strQrys = " Select UST.pRowID, UST.CatgID,  ISNulL(Sys.MainDescr,'') As CatgDescr, " & _
               " UST.DueDate, UST.TaskTitle, UST.TaskDescr, UST.Completedt, UST.UserID, Us.UserName, " & _
               " DateDiff(day, UST.DueDate, " & CommonFxn.DateCheck.GetStr2DateToSave(strAsOnDate) & ") As DaysOverdue, " & _
               " DateAdd(ss," & CommonFxn.User.TimeDiff & ",UST.recDt) recDt, " & _
               " DateAdd(ss," & CommonFxn.User.TimeDiff & ",UST.recAddDt) recAddDt, UST.recEnable, " & _
               " ISNULL(ul.UserName,'') As recUserName " & _
               " From UserTaskDtl UST " & _
               " Left Join GenMst sys on sys.GenID = '048' And sys.pGenRowID = UST.CatgID " & _
               " Left outer join UserMaster ul On ul.pUserID = UST.recUser " & _
               " Left join UserMaster us On us.pUserID = UST.UserID " & _
               " Where 1=1 "
            '==================== Added by vinay Rai for requirment of Indian_Inc======================
            If blnTaskToDo And CommonFxn.User.IsAdmin Then
                strQrys &= "And UST.UserID = '" & Trim(strUserID) & "' "
            Else
                strQrys &= "And UST.UserID = '" & CommonFxn.User.ID & "' "
            End If



            If Trim(cboCategory.SelectedItem.Value) <> "" Then strQrys &= " And UST.CatgID ='" & cboCategory.SelectedItem.Value & "' "
            If Trim(strUserRange) <> "" Then strQrys &= " And Ust.pRowID in (" & strUserRange & ") "

            Select Case Val(cboStatus.SelectedValue)
                Case 1              ' Pending
                    strQrys &= " And UST.recEnable = 1 And UST.CompleteDt is null"
                Case 2              ' Overdue
                    strQrys &= " And UST.recEnable = 1 And UST.CompleteDt is null And DateDiff(day, UST.DueDate, " & CommonFxn.DateCheck.GetStr2DateToSave(strAsOnDate) & ") >= 0"
                Case 3              ' Completed
                    strQrys &= " And UST.recEnable = 1 And UST.CompleteDt is not Null "
                Case 4              ' Cancelled
                    strQrys &= " And UST.recEnable = 0 "
                Case Else           ' All
                    ' DO Nothing
            End Select
            If Trim(txtSearch.Value) <> "" Then
                strQrys &= " And ( UST.TaskTitle like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or UST.TaskDescr like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or Us.UserName like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or Sys.MainDescr like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%') "
            End If
            strQrys &= " Order By UST.pRowID"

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
        ''        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
        ''            Dim i, intCanDelete As Int16
        ''            Dim strQry, arrCheck(), arrChk() As String

        ''            arrCheck = Request.Form.GetValues("chkRemove")
        ''            If arrCheck Is Nothing Then Exit Sub

        ''            For i = 0 To UBound(arrCheck)
        ''                arrChk = Split(arrCheck(i), "|")
        ''                If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

        ''                intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        ''                If intCanDelete >= 0 Then
        ''                    strQry = "Delete From UserTaskDtl Where pRowID = '" & arrChk(0) & "' "
        ''                    intCanDelete = CommonFxn.ExecuteQuery(strQry)
        ''                End If

        ''                If intCanDelete >= 0 Then
        ''                    CommonFxn.ExecuteQuery("COMMIT TRAN")
        ''                Else
        ''                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
        ''                End If

        ''                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        ''                    & IIf(intCanDelete >= 0, 1, 0) & "`" & arrChk(1)
        ''            Next
        ''            FillUserList()
        ''        End Sub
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
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.UserTaskNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('USERTASKNAV', UserTaskNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
