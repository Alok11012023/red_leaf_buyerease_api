Namespace BuyerEaseBH
    Partial Class SelectFCR
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public strOptionID, sC1Win, sReturnField, sPostActionButton, strRadioList As String

#Region " Load Data "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            sReturnField = Trim(Request("ReturnField"))
            sPostActionButton = Trim(Request("PostActionButton"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            Me.Title = "Set FCR Date"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files ---------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' -----------------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            sbScript.Append("function SetFCRDate() {" & vbNewLine)
            sbScript.Append("   var sVal = GetValueByID('hdFCRDt')  +'|'+ GetValueByID('hdType');" & vbNewLine)
            If Trim(sC1Win) <> "" Then
                If Trim(sReturnField) <> "" Then sbScript.Append("SetParentWindowValueByID('" & Trim(sReturnField) & "','',sVal);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append(" SetParentWindowAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            Else
                If Trim(sReturnField) <> "" Then sbScript.Append("SetParentValueByID('" & Trim(sReturnField) & "','',sVal);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append("SetParentAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            End If
            sbScript.Append("  jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            'sbScript.Append("   window.returnValue = ''+document.Form1.hdFCRDt.value  +'|'+ document.Form1.hdType.value +'';" & vbNewLine)
            'sbScript.Append("   window.close();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
