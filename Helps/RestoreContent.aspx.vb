Namespace BuyerEaseBH
    Partial Class RestoreContent
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DicCapFxn As DictionaryCaption

        Public dtFormContent, dtFormConfig As DataTable
        Public strOptionID, sC1Win, sReturnField, sPostActionButton, strFormID, strFormDs As String

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(RestoreContent))
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strFormID = Trim(Request("FormID"))
            sReturnField = Trim(Request("ReturnField"))
            sPostActionButton = Trim(Request("PostActionButton"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' --- Load Form Contents ----------------------------------------------------
            If strFormID = "FEEDBACKLISTDETAILS" Then DicCapFxn.LoadDictionaryCaption("00")
            dtFormContent = FrontObject.GetFormConfig(strFormID, "sys.IsApplicable > 0 And sys.ShowNoShow = 0")
            If dtFormContent.Rows.Count > 0 Then strFormDs = Trim(dtFormContent.Rows(0).Item("FormDs"))
            '----------------------------------------------------------------------------
            Me.Title = strFormDs
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("RestoreContent")
            BuildClientSideScript()
        End Sub
        Public Sub DisplayContents()
            Dim intLoopCount As Integer
            If IsNothing(dtFormContent) Then Exit Sub
            If dtFormContent.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellpadding='2' cellspacing='0' border='0' align='center' width='90%'>")

            Response.Write("<tr class='GroupHead' style='height:22'>")
            Response.Write("<td colspan='2'>&nbsp;" & IIf(Not IsNothing(DicCapFxn), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~104"), "Restore Hidden Components") & "&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right'>")
            Response.Write("<input type='button' id='btnbck' name='btnbck' value='" & IIf(Not IsNothing(DicCapFxn), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99"), "Exit") & "' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:jsC1Window_Hide(" & Chr(34) & Trim(sC1Win) & Chr(34) & ")' tabindex='94' />&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            For intLoopCount = 0 To dtFormContent.Rows.Count - 1
                Response.Write("<tr id='tr" & Trim(dtFormContent.Rows(intLoopCount).Item("ContentID")) & "'>")
                Response.Write("<td width='1%' class='BorderLeft BorderBottom'>&nbsp;</td>")
                Response.Write("<td width='99%' colspan='2' align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                Response.Write("<input type='button' name='btnContent' id='btnContent' " _
                    & " value='  " & Replace(Trim(dtFormContent.Rows(intLoopCount).Item("ContentDs")), "'", "&#39;") & "' " _
                    & " onclick='javascript:ShowContent(" & Chr(34) & Trim(dtFormContent.Rows(intLoopCount).Item("ContentID")) & Chr(34) & ")' " _
                    & " class='InputNoBorder questext2' style='width:100%; height: 20px; text-align: left; background-color: transparent;' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            Next
            Response.Write("</table>")
        End Sub

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("   InitJS('RestoreContent', RestoreContent, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)

            '-------------------------Show Content-----------------------------
            sbScript.Append("function ShowContent(jContentID) { " & vbNewLine)
            If Trim(sC1Win) <> "" Then
                If Trim(sReturnField) <> "" Then sbScript.Append("  SetParentWindowValueByID('" & Trim(sReturnField) & "','',jContentID);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append(" SetParentWindowAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            Else
                If Trim(sReturnField) <> "" Then sbScript.Append("  SetParentValueByID('" & Trim(sReturnField) & "','',jContentID);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append(" SetParentAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            End If
            sbScript.Append("  jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            ' ----- Page Load ------------------------------------------
            sbScript.Append("function jsContentPageLoad() { " & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '500~240'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & FrontObject.FixJSText(Trim(strFormDs)) & "...'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(500, 240, true); " & vbNewLine)
                End If
            End If
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
