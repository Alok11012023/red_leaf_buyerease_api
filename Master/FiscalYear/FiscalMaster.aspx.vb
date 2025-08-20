Namespace BuyerEaseBH

    Partial Class FiscalMaster
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public dtFiscalYear As DataTable
        Public intPageSize, intSelectedPage, intTotalPages, IntDtFormat, intOpenMode As Integer
        Public strOptionID, strpRowId, strRemoveStatus, strRefURL As String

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

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            ' ----- Initialize Form Variables ----------------------------------
            Ajax.Utility.RegisterTypeForAjax(GetType(FiscalMaster))

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strpRowId = Request("pRowID")
            intOpenMode = Request("OpenMode")

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            IntDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            If Not Page.IsPostBack Then
                txtSearch.Value = Request("Search")
                BtnSearchGo_ServerClick(sender, e)
            End If

            FillData()

            ' ----- Set Form Attributes ----------------------------------------
            Me.Title = "Fiscal Year Master"
            ' ------------------------------------------------------------------
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick, btnRefresh.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub
#End Region

#Region " Load Data "
        Private Sub FillData()
            Dim strQry As String
            Dim DataSet As New DataSet

            ' --- Build Query ----------------------------------------
            strQry = "Select pRowID, YearName, ISNULL(YearID,YearName) As YearID, FromDate, ToDate, recEnable, recDirty " & _
                " From FinancialYear Where 1=1 "

            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( YearName like '%" & Replace(txtSearch.Value, "'", "''") & "%' " & _
                    " Or YearID like '%" & Replace(txtSearch.Value, "'", "''") & "%' " & _
                    " ) "
            End If
            strQry &= "Order by ToDate Desc "
            ' --------------------------------------------------------

            ' --- Load Data ------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtFiscalYear = DataSet.Tables(0)
            ' --------------------------------------------------------

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Sub
        Public Sub FillGrid()
            If IsNothing(dtFiscalYear) Then Exit Sub

            Dim iLoop, intStartRow, iCheckbox, iEnabled, iDisabled As Integer
            Dim strValue, strAnchorString As String
            Dim blnDelete, blnEnable, blnDisable As Boolean

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
            blnDisable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderTopSilver'>&nbsp;Year Name&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Short Name&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Period&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightSilver BorderTopSilver'>&nbsp;")
            If (blnDelete Or blnEnable Or blnDisable) Then
                Response.Write("Select")
                If dtFiscalYear.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Details -----------------------------------------------------------------
            intStartRow = (intSelectedPage * intPageSize) : iCheckbox = 0 : iEnabled = 0 : iDisabled = 0
            For iLoop = intStartRow To dtFiscalYear.Rows.Count - 1
                If iLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorString = "javascript:OpenFiscalYearEntry(2," & Chr(34) & dtFiscalYear.Rows(iLoop).Item("pRowID") & Chr(34) & ")"

                Response.Write("<tr>")

                ' Icon
                Response.Write("<td nowrap align='center' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>")
                strValue = IIf(Val(dtFiscalYear.Rows(iLoop).Item("recEnable")) < 1, FrontCommon.IconInfoTypeEnum.CrossBlue, FrontCommon.IconInfoTypeEnum.Blank)
                Response.Write("<img src='" & FrontObject.GetIcon(Val(strValue)) & "' />")
                Response.Write("</td>")

                ' Year Name
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtFiscalYear.Rows(iLoop).Item("YearName"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Short Name
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtFiscalYear.Rows(iLoop).Item("YearID"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Period
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = CommonFxn.DateCheck.DateToString(dtFiscalYear.Rows(iLoop).Item("FromDate")) & " to " & CommonFxn.DateCheck.DateToString(dtFiscalYear.Rows(iLoop).Item("ToDate"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Select Checkbox
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
                If blnDelete Or blnEnable Or blnDisable Then
                    strValue = "<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtFiscalYear.Rows(iLoop).Item("pRowID") & "|" & dtFiscalYear.Rows(iLoop).Item("YearName") & "' />"
                    iCheckbox += 1
                Else : strValue = "&nbsp;"
                End If
                Response.Write("" & strValue & "</td>")

                Response.Write("</tr>")

                If Val(dtFiscalYear.Rows(iLoop).Item("recEnable")) = 1 Then iEnabled += 1
                If Val(dtFiscalYear.Rows(iLoop).Item("recEnable")) < 1 Then iDisabled += 1
            Next
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='5' align='right' valign='middle' class='BorderTopSilver questext2'>")
            If blnEnable And iDisabled > 0 Then
                Response.Write("<input type='button' id='btnEnableJS' name='btnEnableJS' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(2,'Enable','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDisable And iEnabled > 0 Then
                Response.Write("<input type='button' id='btnDisableJS' name='btnDisableJS' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(1,'Disable','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDelete And iLoop > 0 Then
                Response.Write("<input type='button' id='btnRemoveJS' name='btnRemoveJS' value='Delete' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
        End Sub
#End Region

#Region " Delete, Enable, Disable "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String

            iAction = Val(Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then
                    If intJobDone >= 0 Then
                        intJobDone = IIf(CommonFxn.CheckForeignKey("FinancialYear", "", arrChk(0)), -1, 0)
                        If intJobDone >= 0 Then
                            strQry = "Delete from FinancialYear where pRowID = '" & arrChk(0) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "FinancialYear Master")
                        End If
                    End If
                ElseIf iAction = 1 Or iAction = 2 Then
                    strQry = "Update FinancialYear SET recEnable = " & (iAction - 1) & " " & _
                        " WHERE pRowID = '" & arrChk(0) & "' "
                    intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), IIf(iAction < 2, "Disabled", "Enabled"), "FinancialYear Master")
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone >= 0, 1, 0) & "`" & arrChk(1)
            Next
            FillData()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.FiscalMaster,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('FISCALMASTER', FiscalMaster, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction, sObj) {" & vbNewLine)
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
            sbScript.Append("       alert('Please select at least ONE Fiscal Year.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Fiscal Year(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sObj, '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- Fiscal Year Entry -----------------------------------------------
            sbScript.Append("function OpenFiscalYearEntry(sMode,sFiscalYearID) {" & vbNewLine)
            sbScript.Append("   window.open('FiscalDetail.aspx?OptionID=" & Trim(strOptionID) & "&intmode='+sMode+'&pRowID='+sFiscalYearID+'','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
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
