Namespace BuyerEaseBH

    Partial Class SystemConfigMore

        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset As New DataSet
        Public dtTable As DataTable

        Public strOptionID, strConfigID, sC1Win, strConfigation, arrConfig() As String
        Public intDtFormat, intMode, intOpenMode As Integer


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

#Region " Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(SystemConfigMore))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            sC1Win = Trim(Request("__gsC1Win"))
            strOptionID = Trim(Request("OptionID"))
            strConfigID = Trim(Request("ConfigID"))
            intOpenMode = Val(Request("OpenMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", "79"), 2, 0)

            ' --- Load Form Contents ----------------------------------------------------

            If Not LoadTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '----------------------------------------------------------------------------
        End Sub

        Private Sub Page_PreRender(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.PreRender
            BuildClientSideScript()
        End Sub

        Private Function LoadTables() As Boolean
            Dim strQry As String
            ' -- Query -------------------------------------------
            strQry = " SELECT sys.GenID, sys.MainID, sys.MainDescr As ModuleName, " & _
                "   sys.SubID, sys.SubDescr AS FieldName, sys.AddOnInfo, sys.numVal2 As SelectedID " & _
                " FROM sysData22 sys " & _
                " WHERE sys.GenID = '" & Trim(strConfigID) & "' AND sys.numVal1 = 1 " & _
                " ORDER BY sys.MainID, sys.SubID " & _
                "           " & Chr(253) & "          " & _
                " SELECT QualityReportConfig FROM CompanyMaster WHERE 1 = 1 "
            ' ----------------------------------------------------

            ' -- Load Details ------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            If (Dataset Is Nothing OrElse Dataset.Tables.Count < 2) Then Return False
            dtTable = Dataset.Tables(0)

            strConfigation = Trim(Dataset.Tables(1).Rows(0).Item("QualityReportConfig"))
            ' ----------------------------------------------------
            Return dtTable.Rows.Count > 0
        End Function
#End Region

#Region " Display "
        Public Sub DisplayContents()
            If IsNothing(dtTable) OrElse dtTable.Rows.Count < 1 Then Exit Sub

            Dim intLoop, intCol, iCount, iSelectedValue As Integer
            Dim strMainID, strSubID, strValue, arr() As String
            Dim blnExpand, blnIsChanged As Boolean

            Response.Write("<table cellpadding='2' cellspacing='0' border='0' align='center' width='100%'>")

            ' --- Form Caption ---------------------------------------
            Response.Write("<tr class='" & IIf(intOpenMode <> 1, "GroupHead", "silver Bold") & " SmallCaps BorderLeftSilver BorderRightSilver' style='height:24'>")
            Response.Write("<td nowrap width='98%' colspan='5'>&nbsp;Configure...&nbsp;</td>")
            Response.Write("<td colspan='2' width='2%' nowrap align='right'>")
            Response.Write("<input id='btnExit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Exit' name='btnExit' onclick='javascript:jsC1Window_Hide(" & Chr(34) & sC1Win & Chr(34) & ")' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' === Populate Data =============================================================================
            intLoop = 0
            While intLoop < dtTable.Rows.Count
                strMainID = Trim(dtTable.Rows(intLoop).Item("MainID"))
                blnIsChanged = False  '' dtTable.Select("MainID = '" & strMainID & "' And urSelectedID <> SelectedID").Length > 0

                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='yellow GroupBorderLeft GroupBorderTop'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgMain" & strMainID & "' id='exImgMain" & strMainID & "' />")
                Response.Write("</td>")
                Response.Write("<td noWrap width='12%' colspan='2' align='left' valign='middle' class='yellow GroupBorderTop'>")
                Response.Write("&nbsp;<a id='Department' class='questions SmallCaps " & IIf(blnIsChanged, "Bold", "") & "' " _
                    & " href='javascript:ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)'>")
                Response.Write("" & Trim(dtTable.Rows(intLoop).Item("ModuleName")) & "</a>&nbsp;")
                Response.Write("</td>")

                For intCol = 3 To 0 Step -1
                    strValue = IIf(intCol = 3, "Final", IIf(intCol = 2, "Mid-line", IIf(intCol = 1, "Initial", "Prelim")))
                    Response.Write("<td id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                        & " style='display: " & IIf(blnExpand, "", "none") & "' " _
                        & " noWrap width='22%' align='left' valign='bottom' class='yellow silverColor " & IIf(intCol = 0, "GroupBorderRight", "BorderRight") & " GroupBorderTop' NinePX>")
                    Response.Write("&nbsp;" & strValue & "&nbsp;</td>")

                    Response.Write("<td id='exMain" & strMainID & "Not' name='exMain" & strMainID & "Not' " _
                        & " style='display: " & IIf(blnExpand, "none", "") & "' " _
                        & " noWrap width='22%' align='left' valign='middle' class='yellow " & IIf(intCol = 0, "GroupBorderRight", "BorderRight") & " GroupBorderTop'>")
                    Response.Write("&nbsp;</td>")
                Next

                Response.Write("</tr>")

                Do While intLoop < dtTable.Rows.Count AndAlso Trim(dtTable.Rows(intLoop).Item("MainID")) = Trim(strMainID)
                    strSubID = Trim(dtTable.Rows(intLoop).Item("SubID"))

                    Response.Write("<tr id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                        & " style='display: " & IIf(blnExpand, "", "none") & "'>")
                    Response.Write("<td noWrap width='1%' valign='top' class='GroupBorderLeft BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap colspan='2' width='11%' valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("&nbsp;" & Trim(dtTable.Rows(intLoop).Item("FieldName")) & "&nbsp;")
                    Response.Write("<input type='hidden' id='hdMainID' name='hdMainID' value='" & Trim(dtTable.Rows(intLoop).Item("MainID")) & "' />")
                    Response.Write("<input type='hidden' id='hdSubID' name='hdSubID' value='" & Trim(dtTable.Rows(intLoop).Item("SubID")) & "' />")
                    Response.Write("</td>")

                    For intCol = 3 To 0 Step -1
                        iSelectedValue = Val(Mid(strConfigation, (IIf(intCol = 0, 4, intCol) * 100) + Val(strSubID), 1))
                        blnIsChanged = iSelectedValue <> Val(dtTable.Rows(intLoop).Item("SelectedID"))

                        Response.Write("<td nowrap width='22%' class='" & IIf(intCol = 0, "GroupBorderRight", "BorderRight") & " BorderTop questext2'>")
                        Response.Write(FrontObject.BuildHTMLCombo(Trim(dtTable.Rows(intLoop).Item("AddOnInfo")), _
                            "cboRule_" & intCol & "_" & strSubID, iSelectedValue, "", iCount, intMode > 0, "98%", "", _
                            "InputNoBorder questext2" & IIf(blnIsChanged, " Bold", ""), 0))
                        Response.Write("</td>")
                    Next
                    Response.Write("</tr>")

                    intLoop += 1
                Loop
            End While
            ' ===============================================================================================

            Response.Write("<tr>")
            Response.Write("<td colspan='3' align='left' valign='top' class='GroupBorderTop questext2'>&nbsp;")
            Response.Write("<input type='button' name='btnLoadDef' id='btnLoadDef' value='Load Default' class='InputButtonBorder XXSmall' style='WIDTH: 100px; HEIGHT: 20px' onclick='javascript:callSubmit(2);'/>")
            Response.Write("</td>")
            Response.Write("<td colspan='2' align='left' valign='top' class='GroupBorderTop questext2'>&nbsp;</td>")
            Response.Write("<td colspan='2' align='right' valign='top' class='GroupBorderTop questext2'>")
            Response.Write("<input type='button' name='btnSubmit' id='btnSubmit' value='Save' class='InputButtonBorder XXSmall' style='WIDTH: 80px; HEIGHT: 20px' onclick='javascript:callSubmit(1);'/>")
            Response.Write("&nbsp;<input id='btnExit' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Exit' name='btnExit' onclick='javascript:jsC1Window_Hide(" & Chr(34) & sC1Win & Chr(34) & ")' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnSave_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSave.ServerClick
            Dim strSQL, strSave As String

            If Val(hdSubmitType.Value) < 1 Then Exit Sub

            strSave = Replace(Space(500), " ", "0")

            If Val(hdSubmitType.Value) < 2 Then GetRuleList(strSave)

            ' -- Update Company Details -----------------------------------
            strSQL = "UPDATE CompanyMaster SET QualityReportConfig = '" & strSave & "' WHERE 1=1 "
            CommonFxn.ExecuteQuery(strSQL)
            ' -------------------------------------------------------------

            ' -- Load Details ---------------------------------------------
            LoadTables()
            ' -------------------------------------------------------------
        End Sub
        Private Sub GetRuleList(ByRef sConfig As String)
            If IsNothing(dtTable) OrElse dtTable.Rows.Count < 1 Then Exit Sub

            Dim intLoop, intCol, iSelectedValue, iPos As Integer
            Dim strSubID As String

            sConfig = Replace(Space(500), " ", "0")
            For intLoop = 0 To dtTable.Rows.Count - 1
                strSubID = Trim(dtTable.Rows(intLoop).Item("SubID"))

                For intCol = 3 To 0 Step -1

                    iSelectedValue = Val(Request("cboRule_" & intCol & "_" & strSubID))
                    iPos = (IIf(intCol = 0, 4, intCol) * 100) + Val(strSubID)
                    sConfig = Mid(sConfig, 1, iPos - 1) & iSelectedValue & Mid(sConfig, iPos + 1, 500)
                Next

            Next

        End Sub
#End Region

#Region " Client-Side Script "
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            ' ----- Register for AJAX v1 --------------------------------------
            sbScript.Append(" <script type='text/jscript' language='javascript' src='ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append(" <script type='text/javascript' language='javascript' src='ajax/BuyerEaseBH.SystemConfigMore,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('SYSTEMCONFIGMORE', SystemConfigMore, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            ''------ Form Submit ------------------------------------
            sbScript.Append(" function callSubmit(jType){ " & vbNewLine)
            sbScript.Append("   if(jType<1) return; " & vbNewLine)
            sbScript.Append("   if(!confirm('Do you want to ' +((jType>1)? 'Load Default': 'Save') + ' configration.')) return false;" & vbNewLine)
            sbScript.Append("   document.getElementById('" & hdSubmitType.ClientID & "').value = jType;" & vbNewLine)
            sbScript.Append("   document.getElementById('" & btnSave.ClientID & "').click();" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            '' ----------------------------------------------------

            '------ Page Load --------------------------------------
            sbScript.Append(" function pLoad(){ " & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '720~540'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', 'Configure...'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(440, 480, true); " & vbNewLine)
                End If
            End If
            sbScript.Append(" } " & vbNewLine)
            '-------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
