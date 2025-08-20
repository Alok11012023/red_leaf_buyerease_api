Namespace BuyerEaseBH

    Partial Class MaterialNavDtl
        Inherits System.Web.UI.Page

        Public strItemType, strItemDescr, strCatgID, strMaterialID, strFilterVal, strFrmState, strAnchorStringDtl, jCriteria, strVal As String
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset As New DataSet
        Public DtMaterial, DtCategory As DataTable
        Public dr(), Ndr As DataRow

        Public strOptionID, strItemTypeID, strItemCatgID, HelpIdField, HelpTextfield, strStyleID, strSetTnAType, strParamString, strParamText, arrParamString(), strRemoveStatus, strSearchOn As String
        Public FieldIndex, FieldReturnVal, intDtFormat, intOpenMode, intNAVMode, intPageSize, intSelectedPage, intTotalPages As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(MaterialNavDtl))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            intNAVMode = Val(Request("NAVMode"))
            strItemTypeID = Trim(Request("ItemTypeID"))
            strItemCatgID = Trim(Request("ItemCatgID"))
            strParamString = Trim(Request("ParamInfo"))
            strSearchOn = Trim(Request("SearchOn"))
            HelpIdField = Trim(Request("IdField"))
            HelpTextfield = Trim(Request("TextField"))
            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)
            FieldReturnVal = Val(Request("FieldReturn"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Advance Search String -------------------------------------
            strStyleID = Trim(Request("hdMatID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            ' --------------------------------------------------------------

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------

            If Not Page.IsPostBack Then
                FillItemType()
                cboItemType_SelectedIndexChanged(sender, e)
            End If

            LoadDetail()
            Me.Title = Trim(strItemDescr) & " Master"
        End Sub
        Private Sub cboItemType_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboItemType.SelectedIndexChanged
            Dim strSql As String
            Dim intloop As Integer
            ' -- Load Material Category ---------------------------------------
            strSql = " Select Catg.pGenRowID as CatgID, Catg.SubDescr as Category " & _
                 " From gdMaterialCategory Catg " & _
                 " Inner join SysData22 Sys On Sys.GenID = '03' And Sys.MainID = Catg.MainID " & _
                 " Where Catg.recEnable=1 And Catg.MainID = '" & cboItemType.SelectedItem.Value & "' " & _
                 " Order by Category "
            Dataset = CommonFxn.GetData(strSql)
            cboItemCategory.Items.Clear()
            For intloop = 0 To Dataset.Tables(0).Rows.Count - 1
                FrontObject.Add2DropDown(cboItemCategory, Dataset.Tables(0).Rows(intloop).Item("Category"), Dataset.Tables(0).Rows(intloop).Item("CatgID"))
            Next
            FrontObject.FindDropDown(cboItemCategory, Trim(strItemCatgID))

            btnSearchGo_ServerClick(sender, e)

        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, cboItemCategory.SelectedIndexChanged
            intSelectedPage = 0
            LoadDetail()
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()

            strItemDescr = cboItemType.SelectedItem.Text
            If cboItemCategory.Items.Count > 0 Then strItemDescr &= " - " & cboItemCategory.SelectedItem.Text
            cboItemType.Enabled = cboItemType.Items.Count > 1 And Trim(strItemTypeID) = ""
            cboItemCategory.Enabled = cboItemCategory.Items.Count > 1
        End Sub

#Region " Fill Data "
        Private Sub FillItemType()
            Dim strSql As String
            Dim intloop As Integer
            strSql = " Select DISTINCT sDt.MainID, sDt.MainDescr " & _
                        " From SysData22 sDt  " & _
                        " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' " & _
                        "       And OptionID = '" & strOptionID & "' " & _
                        "       And ur.ExtraParam = sDt.MainID " & _
                        " Where sDt.GenID='03' " & _
                        " Order by sDt.MainID "
            Dataset = CommonFxn.GetData(strSql)
            cboItemType.Items.Clear()
            For intloop = 0 To Dataset.Tables(0).Rows.Count - 1
                FrontObject.Add2DropDown(cboItemType, Dataset.Tables(0).Rows(intloop).Item("MainDescr"), Dataset.Tables(0).Rows(intloop).Item("MainID"))
            Next
            FrontObject.FindDropDown(cboItemType, Trim(strItemTypeID))
        End Sub
        Private Sub LoadDetail(Optional ByVal strProcRange As String = "")
            Dim intLoop As Integer
            Dim strQry, strSearchQry, strItemParticulars As String

            strSearchQry = "" : strItemParticulars = ""
            ' -- Load Material List ----------------------------------------
            strQry = " Select Mat.pRowID, Mat.ItemTypeID, Mat.CategoryID, ISNULL(Mat.ItemNo,'') as ItemNo, "
            For intLoop = 1 To 50
                strQry &= " ISNULL(Mat.Level" & intLoop & ",'') as Level" & intLoop & ", "
                strItemParticulars &= IIf(Trim(strItemParticulars) = "", "", "+' '+") _
                    & " (Case ISNULL(Mat.Level" & intLoop & ",'') When '' Then '' Else " & IIf(intLoop > 1, "', ' +", "") & " ISNULL(Mat.Level" & intLoop & ",'') End) "
                strSearchQry &= " Or ISNULL(Mat.Level" & intLoop & ",'') Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' "
            Next
            strQry &= " Mat.PurchUnitID, Mat.MatCode, " & strItemParticulars & " As ItemParticulars, " & _
                " Mat.recDirty, Mat.recEnable, " & _
                " ISNULL(Catg.CategoryName,'') As Category " & _
                " From MaterialMst Mat " & _
                " Left Join CategoryMst Catg " & _
                "           On Catg.ItemTypeID = Mat.ItemTypeID And Catg.CategoryID = Mat.CategoryID And Catg.recType = 0 " & _
                " Where Mat.ItemTypeID= '" & cboItemType.SelectedValue & "' And Mat.CategoryID  = '" & cboItemCategory.SelectedValue & "'"

            If intNAVMode > 0 Then strQry &= " and Mat.recEnable= 1 "
            If strSearchOn <> "" Then strQry &= " And " & strSearchOn
            If strProcRange <> "" Then strQry &= " And " & strProcRange

            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( Mat.ItemNo Like '%" & FrontObject.PadZeros(Replace(Trim(txtSearch.Value), "'", "''"), 2) & "%' " & _
                    " Or Mat.ItemNo Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Catg.CategoryName,'') Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " " & strSearchQry & " " & _
                    " ) "
            End If
            strQry = strQry & " Order by ItemNo"
            ' --------------------------------------------------------------

            ' -- Load Category Details -------------------------------------
            strQry &= "         " & Chr(253) & " Select CategoryName"
            For intLoop = 1 To 50
                strQry &= ", ISNULL(Catg.Level" & intLoop & ",'') as Level" & intLoop
            Next
            strQry &= " From CategoryMst Catg " & _
                     " Where Catg.CategoryID = '" & cboItemCategory.SelectedValue & "'" & _
                     "      And Catg.ItemTypeID = '" & cboItemType.SelectedValue & "' "
            ' --------------------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            DtMaterial = Dataset.Tables(0)
            DtCategory = Dataset.Tables(1)

            ' --- To Compute Total Number of Pages --------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DtMaterial.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------------
        End Sub
        Public Sub FillGrid()
            'ButtEnable.Visible = False
            'ButtDisable.Visible = False
            'ButtRemove.Visible = False

            If IsNothing(DtCategory) Then Exit Sub
            If DtMaterial.Rows.Count < 1 Then Exit Sub

            Dim i, intStartRow, intIncr, intEnable, intDisable, intLoop, intloop1, iCheckbox As Integer
            Dim strAnchorString As String
            Dim blnCheckBox, blnDelRight, blnEnableRight, blnDisableRight As Boolean
            blnDelRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021", cboItemType.SelectedValue)
            blnEnableRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026", cboItemType.SelectedValue)
            blnDisableRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027", cboItemType.SelectedValue)

            blnCheckBox = intNAVMode = 0 And (blnEnableRight Or blnDisableRight Or blnDelRight)
            iCheckbox = 0
            ' ------------- Heading ---------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr height='5'>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver questext2 Bold'>Code</TD>")
            For intLoop = 1 To 50
                If Len(Trim(DtCategory.Rows(0).Item("Level" & intLoop))) > 0 Then
                    Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver " & IIf(blnCheckBox, "", "BorderRightSilver") & " questext2 Bold'>")
                    Response.Write("" & Trim(DtCategory.Rows(0).Item("Level" & intLoop)) & "</td>")
                End If
            Next
            If blnCheckBox Then
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver BorderRightSilver questext2 Bold'>Select")
                If DtMaterial.Rows.Count > 1 Then
                    Response.Write("<br /><input type='checkbox' id='chkSelectAll' name='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                End If
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            ' ------------- End - Heading ---------------------------------

            ' ------------- Details ---------------------------------------
            intStartRow = (intSelectedPage * intPageSize)
            For i = intStartRow To DtMaterial.Rows.Count - 1
                If i >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                If intNAVMode > 0 Then
                    strAnchorString = "javascript:selectme(" & Chr(34) & Replace(Replace(Replace(Trim(DtMaterial.Rows(i).Item("ItemParticulars")), "'", Chr(253)), " ", Chr(254)), Chr(34), Chr(252)) & Chr(34) & ", " _
                        & " " & Chr(34) & Replace(Replace(Replace(Trim(DtMaterial.Rows(i).Item("pRowID")), "'", Chr(253)), " ", Chr(254)), Chr(34), Chr(252)) & Chr(34) & ", " _
                        & " " & Chr(34) & Replace(Replace(Replace(Trim(DtMaterial.Rows(i).Item("CategoryID")), "'", Chr(253)), " ", Chr(254)), Chr(34), Chr(252)) & Chr(34) & ")"
                Else
                    ''strAnchorString = "javascript:OpenForm(" & Chr(34) & DtMaterial.Rows(i).Item("pRowID") & Chr(34) & ")"
                    strAnchorString = "javascript:OpenFormParamEx(" & Chr(34) & "MaterialEntry.aspx" & Chr(34) & "," & Chr(34) & "OptionID=" & strOptionID & "&ItemTypeID=" & cboItemType.SelectedValue & "&CatgID=" & cboItemCategory.SelectedValue & "&intmode=2&pRowID=" & DtMaterial.Rows(i).Item("pRowID") & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")"
                End If
                Response.Write("<tr>")
                Response.Write("<td width='1%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop'>")
                Response.Write("<a class='questions' " & IIf(DtMaterial.Rows(i).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>")
                Response.Write("" & FrontObject.removeZeros(DtMaterial.Rows(i).Item("ItemNo"), 2) & "</a>&nbsp;</td>")

                For intloop1 = 1 To 50
                    If Len(Trim(DtCategory.Rows(0).Item("Level" & intloop1))) > 0 Then
                        Response.Write("<td align='left' valign='top' class='" & IIf(blnCheckBox, "BorderRight", "BorderRightSilver") & " BorderTop'>")
                        Response.Write("<a class='questions' alt='View Details' href='" & strAnchorString & "'>")
                        Response.Write("" & Trim(DtMaterial.Rows(i).Item("Level" & intloop1)) & "</a>&nbsp;</td>")
                    End If
                Next
                If blnCheckBox Then
                    Response.Write("<td width='1%' align='center' valign='top' class='BorderRightSilver BorderTop'>")
                    Response.Write("&nbsp;<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & DtMaterial.Rows(i).Item("pRowID") & "|" & DtMaterial.Rows(i).Item("ItemNo") & "'/>")
                    iCheckbox += 1

                    Response.Write("</td>")
                End If
                intIncr += 1
                If DtMaterial.Rows(i).Item("recEnable") = 1 Then intEnable += 1
                If DtMaterial.Rows(i).Item("recEnable") <> 1 Then intDisable += 1
                If intIncr = intPageSize Then Exit For
                Response.Write("</tr>")
            Next
            ' ------------- End - Details ---------------------------------


            'ButtEnable.Visible = intNAVMode = 0 And blnEnableRight And intDisable > 0
            'ButtDisable.Visible = intNAVMode = 0 And blnDisableRight And intEnable > 0
            'ButtRemove.Visible = intNAVMode = 0 And blnDelRight And intIncr > 0



            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='6' align='right' valign='middle' class='BorderTopSilver questext2'>")
            If blnEnableRight And intDisable > 0 Then
                Response.Write("<input type='button' id='btnEnableJS' name='btnEnableJS' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(2,'Enable')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDisableRight And intEnable > 0 Then
                Response.Write("<input type='button' id='btnDisableJS' name='btnDisableJS' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(1,'Disable')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDelRight And intIncr > 0 Then
                Response.Write("<input type='button' id='btnRemoveJS' name='btnRemoveJS' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ''Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (13 + IIf(blnColorCode, 1, 0) + IIf(blnDelete Or blnEnable Or blnDisable, 1, 0)) & "'>&nbsp;</td></tr>")
            ' ------------------------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
#End Region

#Region " Delete, Disable, Enable "

        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub

        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone, intCounter As Int16
            Dim strQry, arrCheck(), arrChk(), strFilePath As String
            iAction = 0

            iAction = (Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then

                    intJobDone = IIf(CommonFxn.CheckForeignKey("GENMST", strStyleID, arrChk(0)), -1, 0)
                        If intJobDone >= 0 Then
                            strQry = " Delete From MaterialStockTable Where MaterialID = '" & Trim(arrChk(0)) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry)
                        End If
                        If intJobDone >= 0 Then
                            strQry = " Delete From RateList Where MaterialID = '" & Trim(arrChk(0)) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry)
                        End If
                        If intJobDone >= 0 Then
                            strQry = "Delete From MaterialMst where pRowID = '" & arrChk(0) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry, strStyleID, "Deletion", "MaterialMst")
                    End If

                ElseIf iAction = 1 Or iAction = 2 Then
                        If intJobDone >= 0 Then
                            strQry = "Update MaterialMst set recEnable = " & (iAction - 1) & " " & _
                                    " where pRowID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, strStyleID, IIf((iAction - 1) = 0, "Disabled", "Enabled"), "MaterialMst")
                        End If
                    End If

                    If intJobDone >= 0 Then
                        CommonFxn.ExecuteQuery("Commit Tran")
                        SetRemoveStatus(1, arrChk(1))
                    Else
                        CommonFxn.ExecuteQuery("Rollback Tran")
                    SetRemoveStatus(0, arrChk(1))
                    End If

            Next
            LoadDetail()
        End Sub

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.MaterialNavDtl,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('MATERIALNAVDTL', MaterialNavDtl, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ---------------------------------------------------------------------- 

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Material'); return false; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() { " & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("}	 " & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
