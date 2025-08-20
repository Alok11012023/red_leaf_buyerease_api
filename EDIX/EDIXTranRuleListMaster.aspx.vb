Namespace BuyerEaseBH
    Partial Class EDIXTranRuleListMaster
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl As DataTable

        Public strOptionID As String
        Public strProfileID, strEDITypeID, arrStr(), strValue, strRemoveStatus As String
        Public intDtFormat As Integer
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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXTranRuleListMaster))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strProfileID = Trim(Request("ProfileID"))
            strEDITypeID = Trim(Request("EDIType"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            btnAdd.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014")
            btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Do you wanty to delete rule(s).');")
            cboFieldName.Attributes.Add("onchange", "return cboFieldName_Changed();")
            FillData()

            Me.Title = "EDI Rule List Master"


        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region
#Region " Fill Data "
        Private Sub FillData()
            Dim strSql As String
            btnRemove.Visible = False
            ' ------- Query For Rule List------------------------------------------------
            strSql = " SELECT pRowID, MasterID As FieldName, EDIMasterDs AS FieldDs   " & _
                " FROM EDIX_RuleList  " & _
                " WHERE EDIProfileID = '" & strProfileID & "' " & _
                "  AND MasterType ='" & strEDITypeID & "' AND ISNULL(MasterID,'') <> '' " & _
                "  AND ISNULL(ParentID,'') <> '' AND ISNULL(EDIMasterDs,'') <> ''  " & _
                "  AND RuleType = 1 AND recEnable > 0 " & _
                "  ORDER BY FieldName, EDIMasterDs "
            ' ---------------------------------------------------------------------------

            ' -------- Query For Field List ---------------------------------------------
            strSql &= "           " & Chr(253) & "            "
            strSql &= " SELECT ph.Table_Name, pm.FieldName " & _
                " From sysEDIProfileMapping pm " & _
                " INNER JOIN sysEDIProfileHdr ph on ph.pRowId = pm.Profile_pRowID " & _
                " WHERE  ph.ProfileID = '" & strProfileID & "' AND ph.EDI_Type = '" & strEDITypeID & "'" & _
                "       AND ISNULL(ph.TranField_Name,'') <> '' " & _
                "       AND ISNULL(pm.MasterType,'') <> '' AND pm.recEnable > 0 "
            ' ---------------------------------------------------------------------------

            ' -------- Query For Profile & EDI Type Detail-------------------------------
            strSql &= "           " & Chr(253) & "            "
            strSql &= " SELECT TOP 1 ph.ProfileName, sd.MainDescr As EDI_Type " & _
                " FROM sysEDIprofileHdr ph " & _
                " INNER JOIN sysData22 sd on sd.MainID = ph.EDI_Type " & _
                " WHERE ph.ProfileID='" & strProfileID & "' AND ph.EDI_Type = '" & strEDITypeID & "'"
            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) Then Exit Sub
            If Dataset.Tables.Count < 1 Then Exit Sub
            dtDtl = Dataset.Tables(0)
            ' ---------------------------------------------------------------------------

            ' --- SET Drop Down List ----------------------------------------------------
            If Dataset.Tables.Count > 1 Then
                If Dataset.Tables(1).Rows.Count > 0 Then
                    FrontObject.FillDropDown(cboFieldName, Dataset.Tables(1))
                End If
            End If
            ' ---------------------------------------------------------------------------

            ' --- Set Form Caption ------------------------------------------------------
            strValue = "Rule List"
            If Dataset.Tables.Count > 2 Then
                If Dataset.Tables(2).Rows.Count > 0 Then
                    strValue = Trim(Dataset.Tables(2).Rows(0)("ProfileName")) & " - " & Trim(Dataset.Tables(2).Rows(0)("EDI_Type")) & " - " & strValue
                End If
            End If
            ltlFormCaption.Text = strValue
            btnRemove.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") And dtDtl.Rows.Count > 0
            ' ---------------------------------------------------------------------------

            ' --- Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ---------------------------------------------------------------------------
        End Sub
        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            'If dtDtl.Rows.Count < 1 Then Exit Sub
            Dim j As Integer
           
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderTopSilver'>Sr.<br/>No.</td>")
            Response.Write("<td nowrap width='36%' align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver'>Field Name</td>")
            Response.Write("<td nowrap width='60%' align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver'>Field Value</td>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver BorderRightSilver'>Select")
            If btnRemove.Visible Then If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRem, this.checked)'/>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td width='2%' class=' BorderLeftSilver BorderTop' align=left valign=top Nowrap>")
                Response.Write("" & Format(j + 1, "##,##0") & "")
                Response.Write("&nbsp;</td>")

                ' Field Name
                Response.Write("<td width='36%' align='left' valign='top' class='BorderLeft BorderTop questions'>")
                Response.Write("" & dtDtl.Rows(j).Item("FieldName") & "")
                Response.Write("&nbsp;</td>")

                ' Field Value
                Response.Write("<td width='60%' align='left' valign='top' class='BorderLeft BorderTop questions'>")
                Response.Write("" & dtDtl.Rows(j).Item("FieldDs") & "")
                Response.Write("&nbsp;</td>")

                'Remove
                Response.Write("<td width='2%' align='center' valign='top' class='BorderLeft BorderTop BorderRightSilver XXSmall'>")
                If btnRemove.Visible Then Response.Write("<input type=checkbox id=chkRem name=chkRem value='" & dtDtl.Rows(j).Item("pRowID") & "!~|" & dtDtl.Rows(j).Item("FieldDs") & "'/>")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
            Next
            '-------------------------------------------------------------------------------------------
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='4'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region "Save"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveRuleList(ByVal sProfileID As String, ByVal sEDITypeID As String, ByVal sMasterID As String, ByVal sMasterDs As String, ByVal sTableName As String) As String
            If (Trim(sMasterID) = "" Or Trim(sMasterDs) = "" Or Trim(sTableName) = "") Then Return "Could not add rule."

            Dim strQry As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strQry = " EXEC EDIX_RuleList_Update @ProfileID='" & sProfileID & "', " & _
                " @MasterType='" & sEDITypeID & "', @MasterID='" & sMasterID & "', " & _
                " @ParentID='" & Replace(sTableName, "'", "''") & "', @EDIMasterDs='" & Replace(sMasterDs, "'", "''") & "', " & _
                " @RuleType=1, @Action=3, @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "', @RecUser='" & CommonFxn.User.ID & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return "Error on inserting data. Please try after some time."
            End If

            Return ""
        End Function
#End Region

#Region " Delete "
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strQry, arrRow(), arrCheck() As String
            Dim i As Integer
            strQry = Request("chkRem")
            If Trim(strQry) = "" Then Exit Sub
            arrRow = strQry.Split(",")
            For i = 0 To arrRow.Length - 1
                arrCheck = Split(arrRow(i), "!~|")
                ' -- Delete EDI Rule List---------------------------------------------
                strQry = " Delete EDIX_RuleList Where  pRowID = '" & Trim(arrCheck(0)) & "' "
                ' --------------------------------------------------------------------
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                      & IIf(Trim(CommonFxn.ExecuteQuery(strQry)) <> 0, 0, 1) & "`" & Trim(arrCheck(1))
            Next
            ' -- Refresh Data ----------------------------------------------------
            FillData()
            ' --------------------------------------------------------------------
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX ---------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXTranRuleListMaster,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ---- Include Script Files ---------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' -----------------------------------------------------------------

            ' ---- Initiate JS ------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EDIXTranRuleListMaster', EDIXTranRuleListMaster, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' -----------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object ------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '------------------------------------------------------------------

            '--------- Open Help-----------------------------------------------
            sbScript.Append(" function OpenSourceHelp(jSourceID, jTextID, jTextName,jFieldIndex) { " + vbNewLine)
            sbScript.Append(" var cbo = document.getElementById('" & cboFieldName.ClientID & "'); ")
            sbScript.Append(" var sTable = cbo.options[cbo.selectedIndex].value;")
            sbScript.Append(" var sField =cbo.options[cbo.selectedIndex].text;")
            sbScript.Append(" window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/helps/HelpForm.aspx?HelpNo='+ jSourceID +'&IdField='+ jTextID +'&TextField='+ jTextName +'&TableName='+sTable+'&FieldName='+sField+'&TextAlso=T&HelpType= '); " + vbNewLine)
            sbScript.Append(" } " + vbNewLine)
            '------------------------------------------------------------------

            '---------- Save Value---------------------------------------------
            sbScript.Append(" function SaveButton_Click() { " + vbNewLine)
            sbScript.Append(" var strMsg = ''; " + vbNewLine)
            sbScript.Append(" var cbo = document.getElementById('" & cboFieldName.ClientID & "'); ")
            sbScript.Append(" var hdVal = document.getElementById('" & hdFieldValue.ClientID & "'); ")
            sbScript.Append(" var sTable = cbo.options[cbo.selectedIndex].value;")
            sbScript.Append(" var sField =cbo.options[cbo.selectedIndex].text;")
            sbScript.Append(" strMsg = EDIXTranRuleListMaster.SaveRuleList('" & strProfileID & "', '" & strEDITypeID & "', sField, hdVal.value, sTable).value; " & vbNewLine)
            sbScript.Append("   if(!IsBlank(strMsg)) { alert(strMsg); } " & vbNewLine)
            sbScript.Append("   else{ document.getElementById('" + btnPageReload.ClientID + "').click(); }" & vbNewLine)
            sbScript.Append(" } " + vbNewLine)
            '------------------------------------------------------------------

            '------------ cboFieldName Changed --------------------------------
            sbScript.Append(" function cboFieldName_Changed() { " + vbNewLine)
            sbScript.Append(" document.getElementById('" & txtFieldValue.ClientID & "').value = ''; ")
            sbScript.Append(" document.getElementById('" & hdFieldValue.ClientID & "').value = ''; ")
            sbScript.Append(" } " + vbNewLine)

            '------------------------------------------------------------------

            '----------Check Item----------------------------------------------
            sbScript.Append(" function CheckItemSelection(jConfirmMessage) { " + vbNewLine)
            sbScript.Append(" var i, chkCount=0; " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkRem.length == null) { " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkRem.checked) chkCount += 1; } " + vbNewLine)
            sbScript.Append(" else { for (i=0;i<document.Form1.chkRem.length;i++) " + vbNewLine)
            sbScript.Append(" { if (document.Form1.chkRem[i].checked) chkCount += 1; }	} " + vbNewLine)
            sbScript.Append(" if(chkCount < 1) { alert('Select files first'); return false; } " + vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage); } " + vbNewLine)
            '------------------------------------------------------------------

            '----------Page Load-----------------------------------------------
            sbScript.Append(" function pload(){ " + vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append(" } " + vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append(" </script> " + vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace
