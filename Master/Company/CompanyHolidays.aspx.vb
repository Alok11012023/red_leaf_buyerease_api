Namespace BuyerEaseBH

    Partial Class CompanyHolidays
        Inherits System.Web.UI.Page

        Public strItemType, strCatgID, strMaterialID, strFilterVal, strFrmState As String
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset As New DataSet
        Public dtHoliday As DataTable

        Public strOptionID, strCompanyID, strMainID, strRemoveStatus As String
        Public intDtFormat, intOpenMode, intMode As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(CompanyHolidays))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strCompanyID = Trim(Request("CompanyID"))
            strMainID = Trim(Request("MainID"))
            intOpenMode = Request("OpenMode")
            intMode = Val(Request("Mode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strMainID), 2, 0)

            If Trim(strCompanyID) = "" Then strCompanyID = FrontObject.RetrieveInfo("CompanyMaster", "1=1", "ISNULL(MIN(pRowID),'')")

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If

            Me.Title = "List of Holiday(s)"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, cboYear.SelectedIndexChanged
            Dim strQry, strYear As String
            strYear = ""
            If cboYear.SelectedIndex >= 0 Then strYear = cboYear.SelectedItem.Text
            If Trim(Request("hdYear")) <> "" Then strYear = Trim(Request("hdYear"))

            ' -- Load Year(s) ------------------------------------
            strQry = "Select Year(HolidayDt) As YearID, Year(HolidayDt) As YearDescr From CompanyHoliday " & _
                " Where CompanyID " & IIf(Trim(strCompanyID) = "", "is null", "= '" & strCompanyID & "' ") & " " & _
                " Group By Year(HolidayDt) Order By YearDescr Desc "
            Dataset = CommonFxn.GetData(strQry)
            FrontObject.FillDropDown(cboYear, Dataset.Tables(0))
            cboYear.Enabled = Dataset.Tables(0).Rows.Count > 1
            cboYear.Visible = Dataset.Tables(0).Rows.Count > 0
            ' ----------------------------------------------------
            FrontObject.FindDropDown(cboYear, strYear)

            cboYear_SelectedIndexChanged(sender, e)
        End Sub
        Private Sub cboYear_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboYear.SelectedIndexChanged
            Dim strQry As String

            ' -- Load Holiday(s) ---------------------------------
            strQry = "Select pRowID, HolidayDt, HolidayDescr " & _
                 " From CompanyHoliday " & _
                 " Where CompanyID " & IIf(Trim(strCompanyID) = "", "is null", "= '" & strCompanyID & "' ") & " " & _
                 "      And Year(HolidayDt) = " & Val(cboYear.SelectedValue) & " " & _
                 "  Order by HolidayDt "
            Dataset = CommonFxn.GetData(strQry)
            dtHoliday = Dataset.Tables(0)
        End Sub

#Region " Display Data "
        Public Sub FillGrid()
            If IsNothing(dtHoliday) Then Exit Sub

            Dim iLoop, iCheckbox As Integer
            Dim strValue, strAnchorString As String
            Dim blnDelete, blnEnable, blnDisable As Boolean

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
            blnDisable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderTopSilver'>&nbsp;Holiday&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Date&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightSilver BorderTopSilver'>&nbsp;")
            If intMode > 0 Then
                Response.Write("Select")
                If dtHoliday.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Details -----------------------------------------------------------------
            For iLoop = 0 To dtHoliday.Rows.Count - 1

                strAnchorString = "javascript:OpenHolidayEntry(2," & Chr(34) & dtHoliday.Rows(iLoop).Item("pRowID") & Chr(34) & ")"

                Response.Write("<tr>")

                ' Icon
                Response.Write("<td nowrap align='center' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>")
                Response.Write("&nbsp;")
                Response.Write("</td>")

                ' Holiday Descr
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtHoliday.Rows(iLoop).Item("HolidayDescr"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Date
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Format(dtHoliday.Rows(iLoop).Item("HolidayDt"), "MMM d (ddd)")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Select Checkbox
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
                If intMode > 0 Then
                    strValue = "<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtHoliday.Rows(iLoop).Item("pRowID") & "|" & dtHoliday.Rows(iLoop).Item("HolidayDescr") & " (" & Format(dtHoliday.Rows(iLoop).Item("HolidayDt"), "d-MMM") & ")" & "' />"
                    iCheckbox += 1
                Else : strValue = "&nbsp;"
                End If
                Response.Write("" & strValue & "</td>")

                Response.Write("</tr>")
            Next
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='5' align='right' valign='middle' class='BorderTopSilver questext2'>")
            If intMode > 0 And iLoop > 0 Then
                Response.Write("<input type='button' id='btnRemoveJS' name='btnRemoveJS' value='Delete' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete','" & btnRemove.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
        End Sub
#End Region

#Region " Delete Holidays "
        Private Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strQry, arrCheck(), arrChk() As String
            Dim intLoop As Int16, intCanDelete As Int16

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")
            For intLoop = 0 To UBound(arrCheck)
                arrChk = Split(arrCheck(intLoop), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
                If intCanDelete >= 0 Then
                    strQry = "Delete From CompanyHoliday where pRowID = '" & arrChk(0) & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQry)
                End If
                If intCanDelete >= 0 Then
                    SetRemoveStatus(1, arrChk(1))
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else
                    SetRemoveStatus(0, arrChk(1))
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Next
            btnSearchGo_ServerClick(sender, e)
        End Sub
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
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.CompanyHolidays,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('COMPANYHOLIDAYS', CompanyHolidays, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction, sObj) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) {  " & vbNewLine)
            sbScript.Append("    alert('Please select at least ONE Holiday to Delete.'); return;  }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Holiday(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sObj, '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- Fiscal Year Entry -----------------------------------------------
            sbScript.Append("function OpenHolidayEntry(sMode,sHolidayID) {" & vbNewLine)
            sbScript.Append("   window.open('CompanyHolidaysEntry.aspx?OptionID=" & Trim(strOptionID) & "&MainID=" & Trim(strMainID) & "&CompanyID=" & Trim(strCompanyID) & "&intMode='+sMode+'&pRowID='+sHolidayID+'','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
