Namespace BuyerEaseBH

    Partial Class EDIRuleListMasterX
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl As DataTable

        Public strOptionID, strProfileID, strMasterType, strMasterID, strRemoveStatus As String
        Public intDtFormat, intFilter As Integer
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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIRuleListMasterX))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strProfileID = Trim(Request("ProfileID"))
            strMasterType = Trim(Request("MasterType"))
            strMasterID = Trim(Request("MasterID"))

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

            btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected Rule(s)?')")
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
            strSql = " SELECT pRowID, ISNULL(EDIMasterDs,'') MasterDs  " & _
                " FROM EDIX_RuleList " & _
                " WHERE EDIProfileID = '" & strProfileID & "' " & _
                "   AND MasterType ='" & strMasterType & "' AND ISNULL(MasterID,'') ='" & strMasterID & "' " & _
                "   AND RuleType = 0 AND recEnable > 0   " & _
                "   Order by EDIMasterDs "
            ' ---------------------------------------------------------------------------

            ' -------- Query For Profile & Master Name ----------------------------------
            strSql &= "           " & Chr(253) & "            "
            strSql &= "  SELECT TOP 1 ph.ProfileName, mp.MasterDisplayName As MasterName   " & _
                " FROM sysEDIprofileHdr ph  " & _
                " INNER JOIN sysEDIprofileMapping mp on mp.Profile_pRowID = ph.pRowID  " & _
                " WHERE ph.ProfileID='" & strProfileID & "' AND mp.MasterType = '" & strMasterType & "' " & _
                " And ISNULL(mp.MasterID,'')='" & strMasterID & "' "

            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) Then Exit Sub
            If Dataset.Tables.Count < 1 Then Exit Sub
            dtDtl = Dataset.Tables(0)
            ' ---------------------------------------------------------------------------

            ' --- Set Form Caption ------------------------------------------------------
            If Dataset.Tables.Count > 1 Then
                If Dataset.Tables(1).Rows.Count > 0 Then
                    ltlFormCaption.Text = Trim(Dataset.Tables(1).Rows(0)("ProfileName")) & " - " & Trim(Dataset.Tables(1).Rows(0)("MasterName")) & " Rule Master"
                End If
            End If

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

            Dim j As Integer
            Dim blnRemove As Boolean

            blnRemove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='5%'  align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderTopSilver'>Sr.<br/>No.</td>")
            Response.Write("<td nowrap  width='70%' align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver'>Description</td>")
            If blnRemove Then
                Response.Write("<td nowrap width='25%' align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver BorderRightSilver'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRem, this.checked)'/>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td width='5%' align='right' valign='top' class=' BorderLeftSilver BorderTop' nowrap>")
                Response.Write(" " & (j + 1) & ". ")
                Response.Write("&nbsp;</td>")

                ' Description
                Response.Write("<td width='70%' align='left' valign='top' class='BorderLeft BorderTop questions'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("MasterDs")) & " ")
                Response.Write("&nbsp;</td>")

                'Remove
                If blnRemove Then
                    Response.Write("<td  width='25%' align='center' valign='top' class='BorderLeft BorderTop BorderRightSilver XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkRem' name='chkRem' value='" & dtDtl.Rows(j).Item("pRowID") & "!~|" & Trim(FrontObject.removeZeros(dtDtl.Rows(j).Item("MasterDs"), 3)) & "'/>")
                    Response.Write("&nbsp;</td>")
                End If
                Response.Write("</tr>")
            Next

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (2 + IIf(blnRemove, 1, 0)) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Delete File "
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
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIRuleListMasterX,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EDIRuleListMasterX', EDIRuleListMasterX, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '----------Check Item----------------------------------------------
            sbScript.Append(" function CheckItemSelection(jConfirmMessage) { " & vbNewLine)
            sbScript.Append(" var i, chkCount=0; " & vbNewLine)
            sbScript.Append(" if (document.Form1.chkRem.length == null) { " & vbNewLine)
            sbScript.Append(" if (document.Form1.chkRem.checked) chkCount += 1; } " & vbNewLine)
            sbScript.Append(" else { for (i=0;i<document.Form1.chkRem.length;i++) " & vbNewLine)
            sbScript.Append(" { if (document.Form1.chkRem[i].checked) chkCount += 1; }	} " & vbNewLine)
            sbScript.Append(" if(chkCount < 1) { alert('Select first'); return false; } " & vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage); } " & vbNewLine)
            '------------------------------------------------------------------

            ' ------------------- Page Load ----------------------------------------
            sbScript.Append(" function pload(){ " & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
