Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH
    Partial Class OffLineAppUserApproval
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public strTitle As String
        Public blnCanPlanOnHoliday, blnShowCommercialInfo, bnlApprove, bnlReject As Boolean
        Public dtHdr, dtDtlHdr, dtRMaterial, dtMaterialProcess, dtMaterial_Inp, dtMaterial_Out As DataTable
        '
        Public sbPageScript, strOptionID, strStyleID, strVPOID, strPOTypes, strParamString, strUserID, strParamText, arrParamString() As String
        Public strCaptionTempPONo, strCaptionBuyerPO, strCaptionConfigPrefix, sValue, strLoggedInQPAID, strSql As String
        Public strRemoveStatus, strCboValue, strCaptionMainID As String
        Public intDtFormat, intMode, intLoadUserSelection, intPOMode, intItemHotStatusRule As Integer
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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(OffLineAppUserApproval))

            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))
            If Not Page.IsPostBack Then txtSearch.Value = FrontObject.FixURL(Trim(Request("QuickSearchValue")))
            intLoadUserSelection = Val(Request("LoadUserSelection"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
            intItemHotStatusRule = Val(CommonFxn.GetValidationValue(10))


            bnlApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026") And Val(CommonFxn.ApplicationValues.Item("NoOfMobileUsers")) > GetTotalApprovedUsers() 'Approve
            bnlReject = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027") 'Reject

            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            strTitle = "Offline Inspection User Approval"

            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("VPOID_" & strVPOID, strParamText)
            strStyleID = Trim(Request("hdStyleID"))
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
            ' --------------------------------------------------------------

            'Fill Gridview Detail By Deepak 01 Oct,14
            If Not FillData() Then Exit Sub
            'Fill Gridview Detail By Deepak 01 Oct,14

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))
            strLoggedInQPAID = FrontObject.RetrieveInfo("SubTeamHdr", "HeadUserID = '" & CommonFxn.User.ID & "' And CONVERT(INT, UserType) = 4 AND recEnable = 1", "pRowID", True, "pRowID Desc")


            ErrorCode2Msg()



        End Sub


        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub




#End Region

#Region " Fill Data "

        Private Function FillData(Optional ByVal strList As String = "") As Boolean
            Dim strSql As String


            ' -- Quick Search ----------------------------------------

            strSql = "SELECT  ROW_NUMBER() OVER(ORDER BY Isnull(O.LastRequestDt,O.recAddDt) DESC) AS RowNumber,O.SNO,Isnull(O.UserID,'') As UserID,Isnull(O.UserName,'') AS UserName,Isnull(O.InsPermissionType,0) As InsPermissionType," & _
                "Isnull(O.StaticIP,'') As StaticIP,Isnull(O.MACID,'') As MACID,Isnull(O.HDDSerialNo,'') As HDDSerialNo,O.recEnable, O.recAddDt,Isnull(O.TotalRequestSend,1) As TotalRequestSend,Isnull(O.LastRequestDt,O.recAddDt) As LastRequestDt," & _
                "Isnull(O.Remarks,'') As Remarks,Isnull(O.ApprovalStatus,0) As ApprovalStatus,UM.LoginName,UM.IsAdmin,UM.Desg,UM.recEnable As UMrecEnable,Isnull(UM.USERName,'') As UMName,Isnull(UM.IsOffLineInspection,0) AS IsOffLineInspection," & _
                "Isnull(UM.OffLineInspectionStaticIP,'') As OffLineInspectionStaticIP,Isnull(UM.OffLineInspectionMACID,'') As OffLineInspectionMACID,0 As UpdateFlag " & _
                "FROM OffLineAppDeviceApproval O Inner Join UserMaster UM on UM.pUserID=O.UserID " & _
                "Where 1=1 And Isnull(O.ApprovalStatus,0)=" & Val(cboApprovalType.SelectedValue) & "  "


            If Trim(txtSearch.Value) <> "" Then
                strSql &= " And ( UM.UserName like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or UM.Desg like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or O.StaticIP like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or O.MACID like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or UM.Email like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%') "
            End If


            'Paging Area Start==By Deepak(11 June 2015)
            strSql = " WITH ROW_TABLE AS (" & strSql & ") " & _
               "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE " & _
               "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
               "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
               "   ORDER BY RowNumber  "
            'Paging Area End==By Deepak(11 June 2015)

            Dataset = CommonFxn.GetData(strSql)

            If IsNothing(Dataset) Then Return False
            ' --- Compute Total Number of Pages Start----------------------By Deepak(11 June 2015)
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If Dataset.Tables.Count > 0 Then If Dataset.Tables(0).Rows.Count > 0 Then intTotalPages = Val(Dataset.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak(11 June 2015)

            Return True

        End Function
        Private Function GetTotalApprovedUsers() As Integer
            Dim strSql As String

            strSql = "select count(distinct UserID) ApprovedUsers from OffLineAppDeviceApproval where ApprovalStatus=1 "

            Dataset = CommonFxn.GetData(strSql)
            Dim intTotalApprovedUsers As Integer
            intTotalApprovedUsers = Val(Dataset.Tables(0).Rows(0)("ApprovedUsers"))
            Return intTotalApprovedUsers

        End Function

        Public Sub BindData()
            Dim strValue As String
            If IsNothing(Dataset) Then Exit Sub
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>Login As</td>")
            Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>User Name</td>")
            Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>Static IP</td>")
            Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>MAC ID</td>")
            Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>Device No</td>")
            'Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>Total Request</td>")
            Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>Last Request Date</td>")

            If Val(cboApprovalType.SelectedValue) < 1 Then Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>Existing Detail</td>")
            Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>Permission Type</td>")


            Response.Write("<td class='silver BorderRightWhite questext2 Bold XXSmall' align='center' valign='middle'>Remarks</td>")
            If Val(cboApprovalType.SelectedValue) < 1 Then
                Response.Write("<td class='silver questext2 Bold XXSmall' align='center' valign='middle'>&nbsp;Select&nbsp;")
                Response.Write("<br />&nbsp;<input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkname','chk',this.checked,'hdUsersCount',true) />&nbsp;")
                Response.Write("</td>")
            End If

            Response.Write("</tr>")
            For i = 0 To Dataset.Tables(0).Rows.Count - 1
                Response.Write("<tr>")
                '1
                Response.Write("<td class='BorderLeft BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='questions' " & IIf(Dataset.Tables(0).Rows(i).Item("UMrecEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='javascript:OpenFormParamEx(" & Chr(34) & "UserEntry.aspx" & Chr(34) & "," & Chr(34) & "OptionID=301083000&UserID=" & Trim(Dataset.Tables(0).Rows(i).Item("UserID")) & "&UserType=" & Val(0) & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "toolbars=no, scrollbars, status" & Chr(34) & ");'>")
                Response.Write(Trim(CommonFxn.DecrypStr("", Dataset.Tables(0).Rows(i).Item("LoginName"), 50)))
                If Dataset.Tables(0).Rows(i).Item("IsAdmin") = 1 Then Response.Write("&nbsp;<sup class='ErrorMessage'>ADMIN</sup>")
                Response.Write("</a>&nbsp;</td>")
                '2
                strValue = Trim(Dataset.Tables(0).Rows(i).Item("UserName")) & _
                IIf(Trim(Dataset.Tables(0).Rows(i).Item("Desg")) <> "", "<br><span class='XXSmall'>(" & Trim(Dataset.Tables(0).Rows(i).Item("Desg")) & ")</span>", "")
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top><a class='questext2 Bold XXSmall' >" & Trim(strValue) & "</A>&nbsp;</td>")
                '3
                Response.Write("<td class='BorderRight BorderBottom' align=center valign=top>")
                Response.Write("<a class='questext2 XXSmall'>" & Trim(Dataset.Tables(0).Rows(i).Item("StaticIP")) & "</a>")
                Response.Write("</td>")
                '4
                Response.Write("<td class='BorderRight BorderBottom' align=center valign=top>")
                Response.Write("<a class='questext2 XXSmall'>" & Trim(Dataset.Tables(0).Rows(i).Item("MACID")) & "</a>")
                Response.Write("</td>")
                '5
                Response.Write("<td class='BorderRight BorderBottom' align=center valign=top>")
                Response.Write("<a class='questext2 XXSmall'>" & Trim(Dataset.Tables(0).Rows(i).Item("HDDSerialNo")) & "</a>")
                Response.Write("</td>")
                '6
                'Response.Write("<td class='BorderRight BorderBottom' align=center valign=top>")
                'Response.Write("<a class='questext2 XXSmall'>" & Trim(Dataset.Tables(0).Rows(i).Item("TotalRequestSend")) & "</a>")
                'Response.Write("</td>")
                '7
                Response.Write("<td class='BorderRight BorderBottom' align=center valign=top>")
                Response.Write("<a class='questext2 XXSmall'>" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(0).Item("LastRequestDt")) & "</a>")
                Response.Write("</td>")
                If Val(cboApprovalType.SelectedValue) < 1 Then
                    '8
                    Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                    Response.Write("Permission:" & IIf(Val(Dataset.Tables(0).Rows(i).Item("IsOffLineInspection")) = 1, "OffLine", IIf(Val(Dataset.Tables(0).Rows(i).Item("IsOffLineInspection")) = 2, "Online and OffLine", "Online")) & "")
                    If Val(Dataset.Tables(0).Rows(i).Item("IsOffLineInspection")) > 0 Then
                        Response.Write("<br>Static IP:" & Trim(Dataset.Tables(0).Rows(i).Item("OffLineInspectionStaticIP")) & "")
                        Response.Write("<br>MAC ID:" & Trim(Dataset.Tables(0).Rows(i).Item("OffLineInspectionMACID")) & "")
                    End If
                    Response.Write("</td>")
                End If


                '9
                Response.Write("<td class='BorderRight BorderBottom' align=center valign=top>")
                Response.Write(FrontObject.BuildHTMLCombo("Select~0|OffLine~1|Both(Off/On)~2", "cboPermissionType_" & i, Val(Dataset.Tables(0).Rows(i).Item("InsPermissionType")), "", 0, strWidth:="80%", strClass:="InputBorder questext2 XXSmall", Editable:=Val(cboApprovalType.SelectedValue) < 1))
                Response.Write("</td>")

                '10
                Response.Write("<td class='BorderRight BorderBottom' align=center valign=top>")
                Response.Write("<textarea id='txtRemarks_" & i & "' PlaceHolder='Enter Remark' name='txtRemarks_" & i & "' TabIndex='189' rows='1' class='inputNoBorder questext2' style='width:80%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(Val(cboApprovalType.SelectedValue) < 1, "", " readOnly ") & ">" & Replace(Dataset.Tables(0).Rows(0).Item("Remarks"), "'", "&#039;") & "</textarea>")
                Response.Write("</td>")

                '11
                If Val(cboApprovalType.SelectedValue) < 1 Then
                    Response.Write("<td class='BorderRight BorderBottom' align='center' valign=top>&nbsp;")
                    Response.Write("<input id='hdSNO_" & i & "' name='hdSNO_" & i & "'  type='hidden' value='" & Val(Dataset.Tables(0).Rows(i).Item("SNO")) & "' />")
                    Response.Write("<input id='hdUserID_" & i & "' name='hdUserID_" & i & "'  type='hidden' value='" & Trim(Dataset.Tables(0).Rows(i).Item("UserID")) & "' />")
                    Response.Write("<input type=checkbox id='chkname_" & i & "' name='chkname_" & i & "' value='" & Dataset.Tables(0).Rows(i).Item("SNO") & "|" & Dataset.Tables(0).Rows(i).Item("UserID") & "'>")
                    Response.Write("&nbsp;</td>")
                End If
                Response.Write("</tr>")
            Next

            Response.Write("</table>")
            Response.Write("<input type='hidden' id='hdUsersCount' name='hdUsersCount' value='" & Dataset.Tables(0).Rows.Count & "' />&nbsp;")
        End Sub

#End Region

#Region " Server Event "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16 : Dim dr() As DataRow : Dim sQuery As String
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            iAction = Val(Request("hdBulkActionType"))

            If Not GetData(Trim(Request("hdBulkActionParameter"))) Then
                ErrorCode2Msg("Could not Material Detail!")
                Exit Sub
            End If

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            dr = Dataset.Tables(0).Select("UpdateFlag=1")
            For i = 0 To dr.Length - 1
                If bnlApprove Then
                    sQuery = " Update OffLineAppDeviceApproval Set InsPermissionType=" & Val(dr(i).Item("InsPermissionType")) & ",Remarks='" & Trim(dr(i).Item("Remarks")) & "',recdt=GetDate(), "
                    sQuery &= "ApprovalStatus=" & iAction & ",recUser='" & CommonFxn.User.ID & "' "
                    sQuery &= "Where SNO=" & Val(dr(i).Item("SNO")) & " And UserID='" & Trim(dr(i).Item("UserID")) & "' "
                    If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not Update Offline Inspection Request Detail!")
                        Exit Sub
                    End If
                    If iAction = 1 Then
                        sQuery = "Update UserMaster Set IsOffLineInspection=" & Val(dr(i).Item("InsPermissionType")) & ",OffLineInspectionMACID='" & Trim(dr(i).Item("MACID")) & "',OffLineInspectionStaticIP='" & Trim(dr(i).Item("StaticIP")) & "',OffLineInspectionHDDSNo='" & Trim(dr(i).Item("HDDSerialNo")) & "' "
                        sQuery &= "Where  pUserID='" & Trim(dr(i).Item("UserID")) & "' "
                        If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not Update Offline Inspection Request Detail!")
                            Exit Sub
                        End If
                    End If
                    bnlApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026") And Val(CommonFxn.ApplicationValues.Item("NoOfMobileUsers")) > GetTotalApprovedUsers()
                End If
            Next

            CommonFxn.ExecuteQuery("Commit Tran")
            FillData()

        End Sub

        Private Function GetData(ByVal shdString As String) As Boolean
            Dim arrCheck(), arrChk(), sUserID, sRemark As String
            Dim dr() As DataRow : Dim blnDirty As Boolean
            Dim iSNo, IsPermissionType As Integer
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")
            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 4 Then Continue For
                iSNo = Val(arrChk(0))
                sUserID = Trim(arrChk(1))
                IsPermissionType = Val(arrChk(2))
                sRemark = Trim(arrChk(3))
                dr = Dataset.Tables(0).Select("SNO=" & iSNo & " And UserID='" & sUserID & "'")
                If dr.Length > 0 Then
                    dr(0).Item("InsPermissionType") = IsPermissionType
                    dr(0).Item("Remarks") = sRemark
                    dr(0).Item("UpdateFlag") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function

        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

        Protected Sub cboApprovalType_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboApprovalType.SelectedIndexChanged
            FillData()
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../../ajax/BuyerEaseBH.VendorPONAV,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VendorPONAV', VendorPONAV, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' -------------------- Page Load ----------------------------------------------

            sbScript.Append("function pload() { " & vbNewLine)

            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If

            sbScript.Append("   var objFrame =  GetObjectByID('ifrBody');" & vbNewLine)

            sbScript.Append("   if(objFrame != null) { " & vbNewLine)
            sbScript.Append("       objFrame.height = screen.availHeight - 330; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------

            '---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("       iLen = getInteger(GetValueByID('hdUsersCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkname_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       {" & vbNewLine)

            sbScript.Append(" var sSNO=getInteger(GetValueByID('hdSNO_' + i)); " & vbNewLine)
            sbScript.Append(" var sUID=GetValueByID('hdUserID_' + i); " & vbNewLine)
            sbScript.Append(" var iPermissionType=getInteger(GetValueByID('cboPermissionType_' + i,'vcbo')); " & vbNewLine)
            sbScript.Append(" var sRemark=GetValueByID('txtRemarks_' + i); " & vbNewLine)
            sbScript.Append(" if(getInteger(iAction)<2){ if(getInteger(iPermissionType)<1){ alert('Please select record permission type!'); return false; } } ")
            sbScript.Append(" if(getInteger(iAction)>1){ if(IsBlank(sRemark)) {  alert('Please enter remarks!'); return false; } } ")

            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + sSNO +'|'+ sUID +'|'+ iPermissionType +'|'+ sRemark;" & vbNewLine)

            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least one record.'); return; }" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)

            sbScript.Append("       if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)
            sbScript.Append("       SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)

            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------




            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

            If Not String.IsNullOrEmpty(sbPageScript) Then
                sbPageScript = "<script type='text/javascript' language='javascript'>" & vbNewLine & sbPageScript & vbNewLine & "</script>"
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@PAGEJSScript" & Convert.ToString(Me.ClientID), sbPageScript.ToString(), False)
            End If
        End Sub
#End Region

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

    End Class

End Namespace
