Namespace BuyerEaseBH
    Partial Class CancellationReason
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public DicCapFxn As DictionaryCaption
        Public FrontObject As FrontCommon
        Public strOptionID As String

        Public dtCancelReason As DataTable
        Public sC1Win, sReturnField, sPostActionButton, strGenID, strCancelID, strCancelDs, strCancelDate As String
        Public intDtFormat, intShowItemStatus As Integer
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim strQry As String
            Dim ds As DataSet

            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            sReturnField = Trim(Request("ReturnField"))
            sPostActionButton = Trim(Request("PostActionButton"))

            strOptionID = Trim(Request("OptionID"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            strGenID = Trim(Request("GenID"))
            strCancelID = Trim(Request("CancelID"))
            strCancelDs = FrontObject.FixURL(Trim(Request("CancelDs")))
            strCancelDate = Trim(Request("CancelDate"))
            intShowItemStatus = Val(Request("ShowItemStatus"))

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(strCancelDate) = "" Then strCancelDate = CommonFxn.DateCheck.DateToString(Now())

            '---Load Cancel Reasons ----------------------------------------------------
            strQry = " Select pGenRowID, MainDescr, 0 As recType from Genmst " & _
                " Where GenID = '" & strGenID & "' " & _
                " UNION Select '' As pGenRowID, 'Others...' As MainDescr, 1 As recType " & _
                " Order by recType, MainDescr "
            ds = CommonFxn.GetData(strQry)
            dtCancelReason = ds.Tables(0)
            '----------------------------------------------------------------------------

            If Val(strGenID) = 365 Then             ' Quality Inspection
                DicCapFxn.LoadDictionaryCaption("00")
                Me.Title = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~108")
            Else
                Me.Title = IIf(Val(strGenID) = 343, "Set Re-Continue Reason", "Set Cancellation Reason")
            End If

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub displayDate()
            If Val(strGenID) = 343 Or Val(strGenID) = 340 Then
                Response.Write("<tr>")
                Response.Write("<td width='1%' class='BorderLeft'>&nbsp;</td>")
                Response.Write("<td align='Left' width='99%' valign='top' class='BorderRight questext2'>")
                Response.Write("<table cellpadding='1' cellspacing='0' border='0' width='100%'>")
                Response.Write("<td nowrap width='1%' align='Left' valign='middle' class='questext2'>Effective Date:&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='Left' valign='middle' class='questext2'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtCancelDate", "hdCancelDate", Trim(strCancelDate), , True, True))
                Response.Write("</td>")
                Response.Write("<td nowrap width='98%' align='Left' valign='middle' class='questext2'>&nbsp;</td>")
                Response.Write("</tr></table>")

                Response.Write("</td>")
                Response.Write("</tr>")
            End If

        End Sub
        Protected Sub DisplayCheckBox()
            Dim strMsg1, strMsg2 As String

            strMsg1 = "" : strMsg2 = ""
            If intShowItemStatus < 1 Then Exit Sub

            If intShowItemStatus = 2 Then
                strMsg1 = "Item is <span class='ErrorMessage Bold'>Discontinuted</span>."
                strMsg2 = "Do you wish to <span class='Bold'>Re-continue</span> it?"
            ElseIf intShowItemStatus = 1 Then
                strMsg1 = "Item is <span class='ErrorMessage Bold'>Enabled</span>."
                strMsg2 = "Do you wish to <span class='Bold'>Dis-continue</span> it?"
            End If

            If Trim(strMsg1) = "" Then Exit Sub

            Response.Write("<tr>")
            Response.Write("<td width='1%' align='left'  class='BorderLeft BorderRight ErrorMessage' colspan='2'>")
            If CommonFxn.GetOption("301061001") Then
                Response.Write("&nbsp;<input id='chkEnable' name='chkEnable' type='checkbox' value='1' />")
                Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkEnable)'>" & strMsg1 & " " & strMsg2 & "<a>")
            Else : Response.Write("&nbsp;" & strMsg1 & "&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
#Region "Client Side Script"
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('CancellationReason', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            ' ---- Set Cancel Reason ----------------------------------------------
            sbScript.Append("function SetCancelReason(jIdx) { " & vbNewLine)
            sbScript.Append("   SetValueByID('rdCancelReason_' + jIdx, 'chk', true); " & vbNewLine)
            sbScript.Append("   SetValueByID('hdCancelReasonID', '' ,GetValueByID('rdCancelReason_' + jIdx)); " & vbNewLine)
            sbScript.Append("   SetAttributeByID('txtCancelReason', '', 'disabled', (IsBlank(GetValueByID('rdCancelReason_' + jIdx)) ? false : true)); " & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('rdCancelReason_' + jIdx))) SetAttributeByID('txtCancelReason', '', 'focus', ''); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Submit Cancel Reason --------------------------------------------

            sbScript.Append("function SubmitCancelReason() {" & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('hdCancelReasonID')) && IsBlank(GetValueByID('txtCancelReason'))) {" & vbNewLine)
            sbScript.Append("       alert('" & IIf(Not IsNothing(DicCapFxn), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~118"), "Please specify Reason!") & "');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtCancelReason', '', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if (GetObjectByID('txtCancelDate') != null && IsBlank(GetValueByID('txtCancelDate'))) {" & vbNewLine)
            sbScript.Append("       alert('" & IIf(Not IsNothing(DicCapFxn), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~119"), "Please specify Date!") & "');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtCancelDate', '', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   var str = '';" & vbNewLine)
            sbScript.Append("   str += '' + GetValueByID('hdCancelReasonID')" & vbNewLine)
            sbScript.Append("       + '|' + (IsBlank(GetValueByID('hdCancelReasonID')) ? GetValueByID('txtCancelReason') : '') + '';" & vbNewLine)
            sbScript.Append("   str += '|';" & vbNewLine)
            sbScript.Append("   str += '' + GetValueByID('txtCancelDate');" & vbNewLine)
            sbScript.Append("   str += '|';" & vbNewLine)
            sbScript.Append("   str += '' + (GetValueByID('chkEnable','nchk') ? 1 : 0);" & vbNewLine)
            sbScript.Append("   ReturnValue(str);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Validate and Return ---------------------------------------------
            sbScript.Append("function ReturnValue(sVal) {" & vbNewLine)
            If Trim(sC1Win) <> "" Then
                If Trim(sReturnField) <> "" Then sbScript.Append("  SetParentWindowValueByID('" & Trim(sReturnField) & "','',sVal);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append(" SetParentWindowAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            Else
                If Trim(sReturnField) <> "" Then sbScript.Append("  SetParentValueByID('" & Trim(sReturnField) & "','',sVal);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append(" SetParentAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            End If
            sbScript.Append("  jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class
End Namespace
