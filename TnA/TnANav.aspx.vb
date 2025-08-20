Namespace BuyerEaseBH

    Partial Class TnANav
        Inherits System.Web.UI.Page

        Protected WithEvents btnSubmit As System.Web.UI.HtmlControls.HtmlInputButton

        Public strItemType, strItemDescr, strCatgID, strMaterialID, strFilterVal, strFrmState As String
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset, dsAsso As New DataSet
        Public DtMaterial, DtCategory As DataTable
        Public DtComboData As DataTable
        Public dr(), Ndr As DataRow

        Public strOptionID, strActivityCalendarType, strStyleID, strProdType, strSetTnAType, strParamString, arrParamString(), strRemoveStatus As String
        Public intDtFormat, intMode, i, intOpenMode, intSetID As Integer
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
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(TnANav))
            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            strActivityCalendarType = Trim(Request("ActivityCalendarType"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            strStyleID = Trim(Request("hdMatID"))

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            intSelectedPage = Val(Request("hdSelectedPage"))

            If Not Page.IsPostBack Then
                FrontObject.FillSysData(cboActivityCalendarType, "47", "", "MainDescr", "numVal1=1")
                FrontObject.FindDropDown(cboActivityCalendarType, strActivityCalendarType)
                cboActivityCalendarType.Visible = (Trim(strActivityCalendarType) = "" Or cboActivityCalendarType.SelectedValue <> Trim(strActivityCalendarType)) And cboActivityCalendarType.Items.Count > 1
                btnSearchGo_ServerClick(sender, e)
            End If

            DtMaterial = FillDetail()

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))

            Me.Title = "Activity Calandar Template - " & Trim(cboActivityCalendarType.SelectedItem.Text)

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboActivityCalendarType.SelectedIndexChanged, btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry As String

            strQry = " Select TnA.pRowID, TnA.ProdRoute, TnA.CalenderDays, " & _
                " ISNULL(TnA.BaseMat,'') As BaseMat, ISNULL(Gen.SubDescr,'') As BaseDescr, " & _
                " TnA.Status, TnA.recEnable,TnA.recDirty " & _
                " From TnAMasterRoute TnA " & _
                " Left Join GenMst Gen On Gen.pGenRowID = TnA.BaseMat " & _
                " Where TnA.ActivityCalendarType = " & Val(cboActivityCalendarType.SelectedValue) & " "
            If strProcRange <> "" Then strQry &= " And " & strProcRange

            If Trim(txtSearch.Value) <> "" Then
                strQry &= "  And (TnA.ProdRoute like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Gen.SubDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' ) "
            End If
            strQry = strQry & " Order by TnA.ProdRoute, TnA.pRowID "

            Dataset = CommonFxn.GetData(strQry)
            FillDetail = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------

        End Function
        Public Sub FillGrid()
            'ButtEnable.Visible = False
            'ButtDisable.Visible = False
            'ButtRemove.Visible = False

            If IsNothing(DtMaterial) Then Exit Sub

            Dim intStartRow, intIncr, intEnable, intDisable, intLoop As Integer
            Dim strAnchorString As String
            Dim IsBaseMaterialApplicable, blnDelRight, blnEnableRight, blnDisableRight As Boolean

            blnDelRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnEnableRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
            blnDisableRight = blnEnableRight
            IsBaseMaterialApplicable = (Val(cboActivityCalendarType.SelectedValue) Mod 10) = 0

            ' ------------- Heading -------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr style='height:22px'>")
            Response.Write("<td width='50%' align='center' valign='middle' class='silver BorderTopSilver BorderLeftSilver BorderRightWhite XXSmall Bold'>" & Trim(cboActivityCalendarType.SelectedItem.Text) & "</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite XXSmall Bold'>Calender Days</td>")
            If IsBaseMaterialApplicable Then Response.Write("<td width='30%' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite XXSmall Bold'>Base Material</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver XXSmall Bold'>Select")
            If DtMaterial.Rows.Count > 0 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
            Response.Write("</td>")
            Response.Write("</tr>")
            If DtMaterial.Rows.Count < 1 Then Exit Sub
            ' -----------------------------------------------------------

            ' ------------- Details -------------------------------------
            intIncr = 0
            intStartRow = (intSelectedPage * intPageSize)
            For intLoop = intStartRow To DtMaterial.Rows.Count - 1
                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                '  strAnchorString = "javascript:OpenTemplateEntry(2," & Chr(34) & DtMaterial.Rows(intLoop).Item("pRowID") & Chr(34) & ", " & Val(cboActivityCalendarType.SelectedValue) & ")"

                strAnchorString = "javascript:jsCallMasterForm(" & Chr(34) & "TNA_ENTRY" & Chr(34) & "," & Chr(34) & DtMaterial.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & Val(cboActivityCalendarType.SelectedValue) & Chr(34) & "," & 2 & "," & strOptionID & ")"
                Response.Write("<tr>")

                Response.Write("<td align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop' >")
                Response.Write("<a class='AncHomePage' " & IIf(DtMaterial.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " " _
                    & " href='" & strAnchorString & "'>" & Trim(DtMaterial.Rows(intLoop).Item("ProdRoute")) & "</a>&nbsp;</td>")

                'Response.Write("<td align='center' valign='top' class='BorderRight BorderTop questions'>")
                Response.Write("<td align='center' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("&nbsp;" & DtMaterial.Rows(intLoop).Item("CalenderDays") & "</td>")

                If IsBaseMaterialApplicable Then
                    '  Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questions'>&nbsp;")
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2'>&nbsp;")
                    If Trim(DtMaterial.Rows(intLoop).Item("BaseDescr")) = "" Then
                        Response.Write("")
                    Else
                        Response.Write("" & Trim(DtMaterial.Rows(intLoop).Item("BaseDescr")) & "")
                    End If
                    Response.Write("</td>")
                End If

                Response.Write("<td align='center' valign='top' class='BorderRightSilver BorderTop questions'>")
                Response.Write("<input type='checkbox' id='chkRemAdd_" & intLoop & "' name='chkRemAdd_" & intLoop & "'" _
                    & " " & IIf(blnEnableRight Or blnDisableRight Or blnDelRight, "", " disabled ") & " " _
                    & " value='" & DtMaterial.Rows(intLoop).Item("pRowID") & "|" & DtMaterial.Rows(intLoop).Item("ProdRoute") & "' />")
                Response.Write("</td>")
                Response.Write("</tr>")

                intIncr += 1
                If DtMaterial.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
                If DtMaterial.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1
                If intIncr = intPageSize Then Exit For
            Next
            ' -----------------------------------------------------------
            Response.Write("<tr><td colspan='" & (3 + IIf(IsBaseMaterialApplicable, 1, 0)) & "' class='BorderTopSilver FourPX'></td></tr>")
            Response.Write("</table>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & DtMaterial.Rows.Count & "' />")
            'ButtEnable.Visible = blnEnableRight And intDisable > 0
            'ButtDisable.Visible = blnDisableRight And intEnable > 0
            'ButtRemove.Visible = blnDelRight And intIncr > 0
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td  align='right' valign='top' class='questext2'>")
            If blnEnableRight And intDisable > 0 Then
                Response.Write("<input type='button' id='ButtEnable' name='ButtEnable' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(2," & Chr(34) & "Enable" & Chr(34) & ");' />&nbsp;")
            End If
            If blnDisableRight And intEnable > 0 Then
                Response.Write("<input type='button' id='ButtDisable' name='ButtDisable' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(1," & Chr(34) & "Disable" & Chr(34) & ");' />&nbsp;")
            End If
            If blnDelRight And intIncr > 0 Then
                Response.Write("<input type='button' id='ButtRemove' name='ButtRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(7," & Chr(34) & "Remove" & Chr(34) & ");' />&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
           
        End Sub
#End Region

#Region " Delete, Disable, Enable "
        'Private Sub ButtDisable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtDisable.ServerClick
        '    DelEnableDisable(0)
        '    DtMaterial = FillDetail()
        'End Sub
        'Private Sub ButtEnable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtEnable.ServerClick
        '    DelEnableDisable(1)
        '    DtMaterial = FillDetail()
        'End Sub
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String

            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            iAction = Val(Request("hdBulkActionType"))
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then
                    If intJobDone >= 0 Then
                        intJobDone = IIf(CommonFxn.CheckForeignKey("GENMST", strStyleID, arrChk(0)), -1, 0)
                        If intJobDone >= 0 Then
                            strQry = "Delete From TnAInspecRouteDtl Where TnAHdrID = '" & Trim(arrChk(0)) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry)
                        End If
                        If intJobDone >= 0 Then
                            strQry = "Delete From TnAInspecRoute Where TnAHdrID = '" & Trim(arrChk(0)) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry)
                        End If
                        If intJobDone >= 0 Then
                            strQry = "Delete From TnAMasterRoute where pRowID = '" & arrChk(0) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry, strStyleID, "Deletion", "TnAMasterRoute")
                        End If

                    End If
                ElseIf iAction = 1 Or iAction = 2 Then
                    If intJobDone >= 0 Then
                        strQry = "Update TnAMasterRoute set recEnable = " & (iAction - 1) & " " & _
                                " where pRowID = '" & arrChk(0) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry, strStyleID, IIf(iAction < 2, "Disabled", "Enabled"), "TnAMasterRoute")
                    End If
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone >= 0, 1, 0) & "`" & arrChk(1)
            Next
            DtMaterial = FillDetail()
        End Sub
        'Private Sub DelEnableDisable(ByVal intRecEnable As Int16)
        '    Dim StrQry, arrCheck(), arrChk() As String
        '    Dim intLoop, intCanDelete As Int16

        '    arrCheck = Request.Form.GetValues("chkRemAdd")
        '    If IsNothing(arrCheck) Then Exit Sub
        '    For intLoop = 0 To UBound(arrCheck)
        '        arrChk = Split(arrCheck(intLoop), "|")
        '        If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

        '        intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
        '        If intCanDelete >= 0 Then
        '            StrQry = "Update TnAMasterRoute set recEnable = " & intRecEnable & " " & _
        '                    " where pRowID = '" & arrChk(0) & "' "
        '            intCanDelete = CommonFxn.ExecuteQuery(StrQry, strStyleID, IIf(intRecEnable = 0, "Disabled", "Enabled"), "TnAMasterRoute")
        '        End If

        '        If intCanDelete >= 0 Then
        '            CommonFxn.ExecuteQuery("Commit Tran")
        '        Else
        '            CommonFxn.ExecuteQuery("Rollback Tran")
        '        End If
        '    Next
        'End Sub
        'Private Sub ButtRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtRemove.ServerClick
        '    Dim strQry, arrCheck(), arrChk() As String
        '    Dim intLoop As Int16, intCanDelete As Int16

        '    arrCheck = Request.Form.GetValues("chkRemAdd")
        '    For intLoop = 0 To UBound(arrCheck)
        '        arrChk = Split(arrCheck(intLoop), "|")
        '        If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

        '        intCanDelete = IIf(CommonFxn.CheckForeignKey("GENMST", strStyleID, arrChk(0)), -1, 0)

        '        If intCanDelete < 0 Then
        '            SetRemoveStatus(0, arrChk(1))
        '        Else
        '            intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
        '            If intCanDelete >= 0 Then
        '                strQry = "Delete From TnAInspecRouteDtl Where TnAHdrID = '" & Trim(arrChk(0)) & "'"
        '                intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '            End If
        '            If intCanDelete >= 0 Then
        '                strQry = "Delete From TnAInspecRoute Where TnAHdrID = '" & Trim(arrChk(0)) & "'"
        '                intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '            End If
        '            If intCanDelete >= 0 Then
        '                strQry = "Delete From TnAMasterRoute where pRowID = '" & arrChk(0) & "'"
        '                intCanDelete = CommonFxn.ExecuteQuery(strQry, strStyleID, "Deletion", "TnAMasterRoute")
        '            End If
        '            If intCanDelete >= 0 Then
        '                SetRemoveStatus(1, arrChk(1))
        '                CommonFxn.ExecuteQuery("Commit Tran")
        '            Else
        '                SetRemoveStatus(0, arrChk(1))
        '                CommonFxn.ExecuteQuery("Rollback Tran")
        '            End If
        '        End If
        '    Next
        '    DtMaterial = FillDetail()
        'End Sub
        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TnANav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('TNANAV', TnANav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemAdd_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemAdd_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected ?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
