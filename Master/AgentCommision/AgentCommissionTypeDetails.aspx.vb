Imports System.Collections.Generic
Imports System.IO
Imports System.Web
Imports System.Data
Imports System.Web.UI.WebControls.DropDownList
Imports System.Data.SqlClient


Namespace BuyerEaseBH

    Partial Class EmployeeDetails
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet()
        Public DatasetAgent As New DataSet()
        Public DatasetProwId As New DataSet()
        Public DatasetProwIdDet As New DataSet()
        Public AgentDetails As DataTable
        Public prowId As DataTable
        Public prowIdDet As DataTable
        Public strEmpType, strOptionID, strpRowID, strfpRowID, strPerkspRowID, strImgID, strSearch, strSearchCombo, strRefURL, str2view As String
        Public intMode, intAction, intDtFormat As Int16
        Public BlnDuplicate, BlnHdrDirty As Boolean
        Dim activevalue As Integer
        Dim cmd As SqlCommand
        Dim sql As String
        Dim result As Integer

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
            If Not Page.IsPostBack Then
                Ajax.Utility.RegisterTypeForAjax(GetType(EmployeeDetails))
                CommonFxn = Session("CommonFxn")
                FrontObject = New FrontCommon(CommonFxn)
                strOptionID = Request("OptionID")
                'BtnSave.Attributes.Add("onclick", "SaveMessage()")
                cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

                'strUserID = Trim(Request("UserID"))
                Dim Qrys As String
                Dim Drow As DataRow

                strEmpType = Request("EmpType")
                strpRowID = Request("pRowId")
                strSearch = Request("Search")
                strSearchCombo = Request("SearchCombo")
                If Trim(Request("hdpRowID")) <> "" Then strpRowID = Trim(Request("hdpRowID"))
                strOptionID = IIf(Request("OptionID") = "", "301003000", Request("OptionID"))
                intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
                'FillAgentCommissionDetails()
                LoadlSalesPersonType()
                SalesPerson()

            End If
            If strpRowID <> "" Then

                BtnSave.Value = "Update"
                FillAgentCommissionDetailsWithProwid()

            End If
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region "UserRights"
        Private Sub GetUserRights()
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001", strEmpType) Then
                    Response.Redirect(CommonFxn.GErrorPage)
                End If
            Else
                intMode = 2 'IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If
        End Sub
#End Region
#Region "FillAgentCommissionDetailsWithProwid"
        Private Sub FillAgentCommissionDetailsWithProwid()
            Dim Qrys As String

            Qrys = "SELECT pRowID,AgentCommissionTypeId,AgentCommissionDescription,recEnable,recUser FROM AgentCommissionMaster Where pRowID = '" & Trim(strpRowID) & "' "
            Dataset = CommonFxn.GetData(Qrys)
            AgentDetails = Dataset.Tables(0)
            AgentDetails.AcceptChanges()
            If AgentDetails.Rows.Count > 0 Then

                cboAgentCommissionType.SelectedValue = AgentDetails.Rows(0)("AgentCommissionTypeId").ToString().Trim()
                txtAgentCommissionDescription.Text = AgentDetails.Rows(0)("AgentCommissionDescription").ToString()

            Else

            End If

        End Sub
#End Region
#Region "FillAgentCommissionDetails"
        Private Sub FillAgentCommissionDetails()
            Dim Qrys As String
            Dim Drow As DataRow

            Qrys = " SELECT pRowID,AgentCommissionDescription,'' as SubID,'' as SubDescr,recEnable,recUser,CompID,OrderType FROM AgentCommissionMaster Where pRowID = '" & Trim(strpRowID) & "' "
            Dataset = CommonFxn.GetData(Qrys)
            AgentDetails = Dataset.Tables(0)

            If AgentDetails.Rows.Count = 0 Then
                strpRowID = ""
                intMode = 1
                Drow = AgentDetails.NewRow()
                Drow.Item("pRowID") = ""
                Drow.Item("AgentCommissionDescription") = ""

                Drow.Item("recEnable") = 1
                Drow.Item("recUser") = ""
                Drow.Item("CompID") = ""
                'Drow.Item("UserId") = ""
                ' Drow.Item("UserLogin") = Replace(Space(50), " ", ";")
                AgentDetails.Rows.Add(Drow)
            Else
                'strEmpType = EmployeeTable.Rows(0).Item("ContactType")
            End If
            'FrontObject.FillDropDown(cboOrderType, "PO~0|Invoice~1")

            GetUserRights()
            'LoadlSalesPersonType()
            SalesPerson()

        End Sub
#End Region
#Region "LoadlSalesPersonType"
        Public Sub LoadlSalesPersonType()
            Dim intLoop As Integer
            Dim strQry As String

            strQry = "Select SubID,SubDescr FROM Sysdata22 where GENID=103 Order By SubId"
            Dataset = CommonFxn.GetData(strQry)

            cboAgentCommissionType.Items.Clear()
            For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                FrontObject.Add2DropDown(cboAgentCommissionType, Dataset.Tables(0).Rows(intLoop).Item(1), Dataset.Tables(0).Rows(intLoop).Item(0))
            Next
        End Sub

#End Region
#Region "Load OrderType"
        'Public Sub LoadOrderType()
        '    Dim intLoop As Integer
        '    Dim strQry As String

        '    strQry = ""
        '    Dataset = CommonFxn.GetData(strQry)

        '    cboOrderType.Items.Clear()
        '    For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
        '        FrontObject.Add2DropDown(cboOrderType, Dataset.Tables(0).Rows(intLoop).Item(1), Dataset.Tables(0).Rows(intLoop).Item(0))
        '    Next
        'End Sub

#End Region

#Region "SalesPerson"
        Public Sub SalesPerson()
            Dim strQry As String
            strQry = "Select SubID,SubDescr FROM Sysdata22 where GENID=103 Order By SubId"
            DatasetAgent = CommonFxn.GetData(strQry)
        End Sub
#End Region

#Region "LoadAgentCommissionType"
        Public Sub LoadAgentCommissionType()
            Dim intLoop As Integer
            Dim strQry As String

            strQry = "Select SubID,SubDescr FROM Sysdata22 where GENID=103 Order By SubId"
            Dataset = CommonFxn.GetData(strQry)
            cboAgentCommissionType.Items.Clear()
            For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                FrontObject.Add2DropDown(cboAgentCommissionType, Dataset.Tables(0).Rows(intLoop).Item(1), Dataset.Tables(0).Rows(intLoop).Item(0))
            Next
        End Sub

#End Region
#Region "Use of Ajax"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetEarnings(ByVal strSalId As String) As String
            Dim strQry As String
            Dim dsTemp As DataSet
            Dim dtEarnings As DataTable
            Dim strTotal As String
            Dim intCount As Integer
            strTotal = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            strQry = " Select pRowID,SalPosition,ISNULL(Fld_Name,'')Fld_Name,ISNULL(Head_Name,'')Head_Name " & _
                    " From GenSalaryHead " & _
                    " Where GenSalaryID='" & strSalId & "' and Fld_Name like 'E%' "

            dsTemp = CommonFxn.GetData(strQry)
            dtEarnings = dsTemp.Tables(0)

            If dsTemp.Tables(0).Rows.Count < 1 Then
                strTotal = "0|0|0|0"
            Else
                For intCount = 0 To dtEarnings.Rows.Count - 1
                    strTotal = strTotal & dtEarnings.Rows(intCount).Item("pRowID") & "|" & dtEarnings.Rows(intCount).Item("SalPosition") & "|" & dtEarnings.Rows(intCount).Item("Fld_Name") & "|" & dtEarnings.Rows(intCount).Item("Head_Name") & "~"
                Next

            End If
            Return strTotal
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetDeductions(ByVal strSalId As String) As String
            Dim strQry As String
            Dim dsTemp As DataSet
            Dim dtDeductions As DataTable
            Dim strTotal As String
            Dim intCount As Integer
            strTotal = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            strQry = " Select pRowID,SalPosition,ISNULL(Fld_Name,'')Fld_Name,ISNULL(Head_Name,'')Head_Name " & _
                    " From GenSalaryHead " & _
                    " Where GenSalaryID='" & strSalId & "' and Fld_Name like 'D%' "
            dsTemp = CommonFxn.GetData(strQry)
            dtDeductions = dsTemp.Tables(0)

            If dsTemp.Tables(0).Rows.Count < 1 Then
                strTotal = "0|0|0|0"
            Else
                For intCount = 0 To dtDeductions.Rows.Count - 1
                    strTotal = strTotal & dtDeductions.Rows(intCount).Item("pRowID") & "|" & dtDeductions.Rows(intCount).Item("SalPosition") & "|" & dtDeductions.Rows(intCount).Item("Fld_Name") & "|" & dtDeductions.Rows(intCount).Item("Head_Name") & "~"
                Next
            End If
            Return strTotal
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetTotalLeaves(ByVal strLeaveId As String) As String
            Dim strQry As String
            Dim strTotalLeave As String
            Dim i As Integer
            Dim dsTemp As DataSet
            i = 0
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            strQry = " Select pRowID,ISNULL(LName1,'')LName1,ISNULL(LName2,'')LName2, " & _
                     " ISNULL(LName3,'')LName3,ISNULL(LName4,'')LName4,ISNULL(LName5,'')LName5 " & _
                     " From GenLeave " & _
                     " Where GenRowID = '" & strLeaveId & "' "

            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count < 1 Then
                strTotalLeave = "0|0|0|0|0"
            Else
                'If dtLeave.Rows.Count > 0 Then
                '    If dtLeave.Rows(0).Item("LeavepRowID") <> strLeaveId Then
                '        i = 1
                '    Else
                '        i = 0
                '    End If
                'End If
                'strTotalLeave = dsTemp.Tables(0).Rows(0).Item("LName1") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear1"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth1"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType1"), "0.###") & "~" & _
                '                dsTemp.Tables(0).Rows(0).Item("LName2") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear2"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth2"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType2"), "0.###") & "~" & _
                '                dsTemp.Tables(0).Rows(0).Item("LName3") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear3"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth3"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType3"), "0.###") & "~" & _
                '                dsTemp.Tables(0).Rows(0).Item("LName4") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear4"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth4"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType4"), "0.###") & "~" & _
                '                dsTemp.Tables(0).Rows(0).Item("LName5") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear5"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth5"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType5"), "0.###")
                strTotalLeave = dsTemp.Tables(0).Rows(0).Item("pRowID") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName1") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName2") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName3") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName4") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName5")
            End If
            Return strTotalLeave
        End Function
#End Region

#Region "GetData"

        Private Sub ErrorCode2Msg(ByVal str0ErrMsg As String)
            lblErrorMsg.Text = Trim(str0ErrMsg)
            lblErrorMsg.Visible = Trim(str0ErrMsg) <> ""
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append("<style type='text/css'>.MultiListfamily { BEHAVIOR: url(Relation.htc) }	</style>" & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("AgentCommissionJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/AgentCommissionJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EMPLOYEEDETAILS', EmployeeDetails, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

        Protected Sub BtnSave_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSave.ServerClick

            Dim strAgentMasterQry As String
            Dim strprowSId As String
            Dim Qrys As String
            strpRowID = Request("pRowId")

            If strpRowID = "" Then
                Qrys = "SELECT [dbo].GeneratePK('AgentCommissionMaster','" & CommonFxn.ApplicationValues.Item("Location") & "') As prowId"
                DatasetProwId = CommonFxn.GetData(Qrys)
                prowId = DatasetProwId.Tables(0)
                strprowSId = prowId.Rows(0)("prowId").ToString()
                strAgentMasterQry = " EXEC Insert_AgentCommissionMaster @pRowID='" & strprowSId & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "', @AgentCommissionTypeId='" & cboAgentCommissionType.SelectedValue & "'  , @AgentCommissionDescription='" & txtAgentCommissionDescription.Text & "',  @recEnable=1, @recUser='" & CommonFxn.User.ID & "', @recDt= ''"

                If CommonFxn.ExecuteQuery(strAgentMasterQry, strprowSId, "Insertion", "pRowID") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Generate Agent Commission Master!!")
                    Exit Sub
                End If
            Else

                strAgentMasterQry = " EXEC UPDATE_AgentCommissionMaster @pRowID='" & strpRowID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "', @AgentCommissionTypeId='" & cboAgentCommissionType.SelectedValue & "' ,  @AgentCommissionDescription='" & txtAgentCommissionDescription.Text & "', @recEnable=1, @recUser='" & CommonFxn.User.ID & "', @recDt= ''"
                CommonFxn.ExecuteQuery(strAgentMasterQry)

                If CommonFxn.ExecuteQuery(strAgentMasterQry, strpRowID, "update", "pRowID") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Agent Commission Master!!")
                    Exit Sub
                End If

            End If
            If strpRowID = "" Then
                'ErrorCode2Msg(" Agent Commission Saved Success!!")

                'ScriptManager.RegisterStartupScript(Page, Me.GetType(), "Close Modal Popup", "RedirectPage();", True)
                'ScriptManager.RegisterStartupScript(Me, Page.GetType, "Script", "RedirectPage();", True)

                'Dim script As String = "window.onload = function() { RedirectPage(); };"
                'ClientScript.RegisterStartupScript(Me.GetType(), "RedirectPage", script, True)
                'ClientScript.RegisterStartupScript(GetType(Page), "Javascript", "javascript:RedirectPage(); ", True)

                'ScriptManager.RegisterStartupScript(Me, Me.GetType(), "Javascript", "javascript:RedirectPage(); ", True)

                'ScriptManager.RegisterClientScriptBlock(Me.Page, Me.GetType(), "RedirectPage", "RedirectPage();", True)

                'ScriptManager.RegisterStartupScript(Me, Me.GetType(), "myfunction", "RedirectPage()", True)
                'ScriptManager.RegisterStartupScript(Me, Me.GetType(), Guid.NewGuid().ToString(), "RedirectPage();", True)
                'ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), "waitPage();", True)
                'ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), "RedirectPage();", True)

            Else
            End If
        End Sub
#End Region
    End Class

End Namespace

