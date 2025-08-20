Namespace BuyerEaseBH

    Partial Class FormConfigReportSelection
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public strOptionID As String

        Public dtFormContent, dtFormConfig As DataTable
        Public strFormID, sC1Win, sPostActionButton, strContentID, strFormDs As String
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(FormConfigReportSelection))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strFormID = Trim(Request("FormID"))
            strContentID = Trim(Request("ContentID"))
            sPostActionButton = Trim(Request("PostActionButton"))

            ' --- Load Form Contents ----------------------------------------------------
            dtFormContent = FrontObject.GetFormConfig(strFormID, "ContentID = '" & Trim(strContentID) & "'")
            If dtFormContent.Rows.Count < 1 Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            strFormDs = Trim(dtFormContent.Rows(0).Item("ContentDs"))
            '----------------------------------------------------------------------------

            Me.Title = strFormDs
        End Sub

        Protected Sub Page_PreRender(ByVal sender As System.Object, ByVal e As EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("FormConfigReportSelection")
            BuildClientSideScript()
        End Sub

        Public Sub DisplayContents()
            Dim strValue As String

            Response.Write("<table cellpadding='1' cellspacing='0' border='0' align='center' width='100%'>")
            ' --- Form Caption ---------------------------------------
            Response.Write("<tr class='GroupHead' style='height:22'>")
            Response.Write("<td colspan='2'>&nbsp;Selection Criteria&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right'>")
            Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:jsC1Window_Hide(" & Chr(34) & Trim(sC1Win) & Chr(34) & ")' tabindex='94' />&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            strValue = FrontObject.BuildSelectionCriteriaContent(strFormID, 1, strContentID, "")
            Response.Write(strValue)
            Response.Write("</table>")
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveQuickAccessSelectionSetting(ByVal str0FormID As String, ByVal str0ContentID As String, ByVal strToSave As String) As String
            ' --- Initialize Variables -----------------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            ' ------------------------------------------------------------

            ' --- Save Data ----------------------------------------------
            If Not FrontObject.SaveSelectionCriteriaSetting(str0FormID, str0ContentID, strToSave) Then Return ""
            ' ------------------------------------------------------------
            Return "Saved"
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ResetQuickAccessSelectionSetting(ByVal str0FormID As String, ByVal str0ContentID As String) As String
            ' --- Initialize Variables -----------------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            ' ------------------------------------------------------------

            ' --- Save Data ----------------------------------------------
            If Not FrontObject.ResetQuickAccessSelectionSetting(str0FormID, str0ContentID) Then Return ""
            ' ------------------------------------------------------------

            Return "Success"
        End Function

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("   InitJS('FORMCONFIGREPORTSELECTION', FormConfigReportSelection, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            sbScript.Append("//-----------------------------------------------------------------------	" & vbNewLine)
            sbScript.Append("function ResetQAConfig(jContentID) {" & vbNewLine)
            sbScript.Append("   jRtnVal =  FormConfigReportSelection.ResetQuickAccessSelectionSetting('" & strFormID & "', '" & strContentID & "').value;" & vbNewLine)
            sbScript.Append("   if(IsBlank(jRtnVal)) {" & vbNewLine)
            sbScript.Append("       alert('Could not reset settings.');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)    
            sbScript.Append("   PostAction(0);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function SaveConfig(jVal) {" & vbNewLine)
            sbScript.Append("   var jRtnVal, SaveString;" & vbNewLine)
            sbScript.Append("   SaveString = GetConfig('" & strContentID & "');" & vbNewLine)
            sbScript.Append("   jRtnVal =  FormConfigReportSelection.SaveQuickAccessSelectionSetting('" & strFormID & "', '" & strContentID & "', SaveString).value;" & vbNewLine)
            sbScript.Append("   if(IsBlank(jRtnVal)) {" & vbNewLine)
            sbScript.Append("       alert('Could not save settings.');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   PostAction(jVal);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function GetConfig(jContentID) {" & vbNewLine)
            sbScript.Append("   var i, strSave='', jRtnVal, hdObjID, hdObjType, hdObjVal, hdObjVal1, hdObjVal2, hdObjVal3;" & vbNewLine)
            sbScript.Append("	hdObjID   = eval('document.all.hdObjID'   + jContentID + '');" & vbNewLine)
            sbScript.Append("   hdObjType = eval('document.all.hdObjType' + jContentID + '');" & vbNewLine)
            sbScript.Append("   hdObjVal  = eval('document.all.hdObjVal'  + jContentID + '');" & vbNewLine)
            sbScript.Append("   hdObjVal1 = eval('document.all.hdObjVal1' + jContentID + '');" & vbNewLine)
            sbScript.Append("   hdObjVal2 = eval('document.all.hdObjVal2' + jContentID + '');" & vbNewLine)
            sbScript.Append("   hdObjVal3 = eval('document.all.hdObjVal3' + jContentID + '');" & vbNewLine)
            sbScript.Append("	if(hdObjID == null) return true;" & vbNewLine)
            sbScript.Append("       if (hdObjID.length == null) {" & vbNewLine)
            sbScript.Append("           strSave = hdObjID.value + '~' + hdObjType.value" & vbNewLine)
            sbScript.Append("           +'~' + hdObjVal.value +'~' + hdObjVal1.value" & vbNewLine)
            sbScript.Append("           +'~' + hdObjVal2.value +'~' + hdObjVal3.value;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       else {	" & vbNewLine)
            sbScript.Append("           for(i=0; i<hdObjID.length ; i++){" & vbNewLine)
            sbScript.Append("               strSave += ( IsBlank(strSave) ? '' : '|') + hdObjID[i].value +'~' + hdObjType[i].value" & vbNewLine)
            sbScript.Append("               +'~' + hdObjVal[i].value +'~' + hdObjVal1[i].value" & vbNewLine)
            sbScript.Append("               +'~' + hdObjVal2[i].value +'~' + hdObjVal3[i].value;" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   return strSave;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            '---------- Post Action ---------------------------------------------
            sbScript.Append("function PostAction(jVal) {" & vbNewLine)
            If Trim(sC1Win) <> "" Then
                sbScript.Append("   if(jVal > 1) { " & vbNewLine)
                sbScript.Append("       jsC1Window_SetAttribute('" & sC1Win & "','url','' + jRootPath + '/Helps/FormConfigShuffleDetail.aspx?FormID=" & strFormID & "&ContentID=" & strContentID & "&PostActionButton=" & sPostActionButton & "&CalledFrom=1&__gsC1Win=" & sC1Win & "'); " & vbNewLine)
                sbScript.Append("       return;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
                sbScript.Append("   else " & vbNewLine)
                sbScript.Append("   { SetParentWindowAttributeByID('" & sPostActionButton & "','','click',''); } " & vbNewLine)
            Else
                sbScript.Append("   SetParentAttributeByID('" & sPostActionButton & "','','click','');" & vbNewLine)
            End If
            sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append("function jsContentPageLoad() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '600~500'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & FrontObject.FixJSText(Trim(strFormDs)) & "...'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(600, 500, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region


    End Class
End Namespace

