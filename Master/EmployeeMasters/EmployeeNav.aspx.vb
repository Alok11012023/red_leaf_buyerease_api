Namespace BuyerEaseBH

    Partial Class EmployeeNav
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public strpRowID, strOptionID, strRemoveStatus, strRefURL, strSearchString, strParamText, strStyleID, strParamString, arrParamString() As String
        Public intTotPg As Double
        Public intPageNo, intCboIndex, intPageSize, intRecCount, intSelectedPage, intTotalPages As Integer
        Public dtDtl, dtItem As DataTable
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
            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strOptionID = Request("OptionID")
            strpRowID = Request("pRowID")
            strOptionID = IIf(Request("OptionID") = "", "301091000", Request("OptionID"))
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            'intCboIndex = Val(Request("SearchCombo"))
            strSearchString = Trim(Request("txtSearch"))

            strParamString = Trim(Request("ParamInfo"))

            '' -- Advance Search String -------------------------------------
            strStyleID = Trim(Request("hdStyleID"))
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

            intSelectedPage = Val(Request("hdSelectedPage"))
            '--------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
                txtSearch.Value = strSearchString
            End If


            dtDtl = FillEmployee()

            ButtDisable.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DISABLE selected Items?') ")
            ButtEnable.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to ENABLE selected Items?')")
            ButtRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE selected Items?')")

            Me.Title = "Employee Profile"
        End Sub
#Region "For Paging"
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            btnPageBack.Visible = intSelectedPage > 0
            btnPageNext.Visible = intSelectedPage < intTotalPages - 1
            If intTotalPages > 0 Then
                PageNo.Text = (intSelectedPage + 1) & " Of " & intTotalPages
            Else
                PageNo.Text = ""
            End If
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
        Private Sub btnPageNext_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If intSelectedPage < intTotalPages - 1 Then intSelectedPage += 1
        End Sub
        Private Sub btnPageBack_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If intSelectedPage > 0 Then intSelectedPage -= 1
        End Sub
#End Region


        Private Function FillEmployee(Optional ByVal strProcRange As String = "") As DataTable
            'Dim StrWhere As String
            Dim strQrys As String

            strQrys = "Select Emp.pRowID, Emp.EmpNo, Emp.DeptID,ISNULL(Gend.MainDescr,'') As DeptName, Emp.CompID, Emp.DivID, " _
               & " Emp.DesgID,IsNull(Gendesg.MainDescr,'') As DesgName,  Emp.CardNo, Emp.EmpName, Emp.Sex, Emp.Add1, Emp.Add2, Emp.City, " _
               & " Emp.Zip, Emp.Exprn, Emp.PhoneNo1, Emp.PhoneNo2, Emp.PhoneNo3, Emp.FhName, Emp.Qual1, Emp.recEnable, " _
               & " Emp.DOBirth, Emp.DOJoin, Emp.DOLvng, Emp.EmpImg,ISNULL(Emp.CatgID,'') As CatgID, ISNULL(Gen.MainDescr,'') As CategoryName,  " _
               & " ISNULL(Gen.MainDescr,'') As Department, " _
               & " ISNULL(SC.MainDescr,'') As Divison, " _
               & " ISNULL(Ass.DisplayName,'') As Comp_name " _
               & " From Empmst Emp " _
               & " Left Outer Join GenMst Gend on Emp.DeptID=Gend.PGenRowID and Gend.GenID='405'" _
               & " Left Outer Join GenMst Gendesg on Emp.DesgID=Gendesg.PGenRowID And Gendesg.GenID='410'" _
               & " Left Outer Join GenMSt Sal on Emp.CatgID = Sal.pGenRowID " _
               & " Left Outer Join gdDepartment Gen " _
               & "          On Emp.DeptID=Gen.PGenRowID " _
               & " Left Outer Join Sysdata22 SC On SC.GenID='01' " _
               & "          And Emp.DivID=Sc.MainID " _
               & " Left Outer Join Assoheader Ass " _
               & "          On Emp.CompID =Ass.pRowID " & _
               " where 1=1 "
            If Trim(strProcRange) <> "" Then
                strQrys &= " And Emp.pRowID in (" & strProcRange & ") "
            End If

            If strSearchString <> "" Then
                strQrys = strQrys & " And " & " EmpName like '" & Replace(strSearchString, "'", "''") & "%'"
            End If
            strQrys = strQrys & " Order By Emp.EmpNo"
            DataSet = CommonFxn.GetData(strQrys)
            FillEmployee = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages ------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------


        End Function
        Private Sub ButtDisable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtDisable.ServerClick
            DelEnableDisable(0)
            dtDtl = FillEmployee()
        End Sub
        Private Sub ButtEnable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtEnable.ServerClick
            DelEnableDisable(1)
            dtDtl = FillEmployee()
        End Sub
        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub
        Private Sub DelEnableDisable(ByVal intRecEnable As Int16)
            Dim StrQry, arrCheck(), arrChk() As String
            Dim intLoop, intCanDelete As Int16

            arrCheck = Request.Form.GetValues("chkname")
            If IsNothing(arrCheck) Then Exit Sub

            For intLoop = 0 To UBound(arrCheck)
                arrChk = Split(arrCheck(intLoop), "|")
                If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

                intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
                If intRecEnable >= 0 Then
                    StrQry = "Update EmpMst set recEnable = " & intRecEnable & " " & _
                            " where pRowID = '" & arrChk(0) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(StrQry, strStyleID, IIf(intRecEnable = 0, "Disabled", "Enabled"), "EmpMst")
                End If

                If intCanDelete >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Next
        End Sub
        Private Sub ButtRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtRemove.ServerClick
            Dim strQry, arrCheck(), arrChk() As String
            Dim intLoop, intCanDelete As Int16

            arrCheck = Request.Form.GetValues("chkRemAdd")
            For intLoop = 0 To UBound(arrCheck)
                arrChk = Split(arrCheck(intLoop), "|")
                If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

                intCanDelete = IIf(CommonFxn.CheckForeignKey("ITMMST", strStyleID, arrChk(0)), -1, 0)

                If intCanDelete >= 0 Then intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

                If intCanDelete >= 0 Then
                    strQry = " Delete From EmpRelation Where EmpHdrID = '" & Trim(arrChk(0)) & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQry)
                End If

                If intCanDelete >= 0 Then
                    strQry = " Delete From EmpPerks Where EmpHdrID = '" & Trim(arrChk(0)) & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQry)
                End If

                If intCanDelete >= 0 Then
                    strQry = "Delete From EmpMst where pRowID = '" & arrChk(0) & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, strStyleID, "Deletion", "EmpMst")
                End If
                If intCanDelete >= 0 Then
                    SetRemoveStatus(1, arrChk(1))
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else
                    SetRemoveStatus(0, arrChk(1))
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Next
            dtDtl = FillEmployee()
        End Sub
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
            sbScript.Append(" InitJS('EMPLOYEENAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            
            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
