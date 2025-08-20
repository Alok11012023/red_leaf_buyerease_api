Namespace BuyerEaseBH

    Partial Class InspectionEntryPortSelect
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public dtFormContent As DataTable
        Public sC1Win, strHdShipToList, strBtnPostBack, strOptionID, strShipToList As String
        Public intMode As Integer

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strShipToList = Trim(Request("ShipToList"))
            strHdShipToList = FrontObject.FixURL(Trim(Request("hdSaveField")))
            strBtnPostBack = FrontObject.FixURL(Trim(Request("btnPostBack")))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            Me.Title = "Select Port"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Public Sub DisplayContents()
            Dim intLoop As Integer
            Dim arrRow(), arrVal() As String

            ' --- Form Caption ---------------------------------------
            Response.Write("<table cellpadding='2' cellspacing='0' border='0' align='center' width='100%'>")
            Response.Write("<tr class='GroupHead'>")
            Response.Write("<td nowrap width='1%' align='center'>")
            Response.Write("<input type='checkbox' name='chkAllPort' id='chkAllPort' value='1' onclick='checkAll(document.Form1.chkSelectPort, this.checked)'>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='98%' align='left'>&nbsp;Select Port&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right'>")
            Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:jsC1Window_Hide(" & Chr(34) & sC1Win & Chr(34) & ")' tabindex='94' />&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- Form Data ------------------------------------------
            arrRow = strShipToList.Split("|")
            For intLoop = 0 To arrRow.Length - 1
                arrVal = arrRow(intLoop).Split("~")
                If arrVal.Length < 3 Then ReDim Preserve arrVal(2)

                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='center' class='BorderLeft BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<input type='checkbox' name='chkSelectPort' id='chkSelectPort' value='1' " & IIf(Val(arrVal(2)) > 0, " checked ", "") & ">")
                Response.Write("</td>")
                Response.Write("<td nowrap colspan='2' width='99%' align='left' class='BorderRight BorderBottom Questions'>")
                Response.Write("<input type='hidden' id='hdShipToDs' name='hdShipToDs' value='" & Trim(arrVal(0)) & "' />")
                Response.Write("<input type='hidden' id='hdShipToID' name='hdShipToID' value='" & Trim(arrVal(1)) & "' />")
                Response.Write("<input type='button' name='btnSel' id='btnSel' " _
                    & " value='  " & Replace(Trim(arrVal(0)), "'", "&#39;") & "' " _
                    & " onclick='javascript:SetCheckBox(document.Form1.chkSelectPort, " & intLoop & ")' " _
                    & " class='InputNoBorder Questions' style='width:100%; height: 20px; text-align: left; background-color: transparent;' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            Next
            ' --------------------------------------------------------

            ' --- Save Option ----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='3' nowrap align='right'>")
            Response.Write("<input type='button' name='btnSave' id='btnSave' value='Update' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' onclick='SelectPort()' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            Response.Write("</table>")
        End Sub
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('INSPECTIONENTRYPORTSELECT', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" function SelectPort() {" & vbNewLine)
            sbScript.Append("   var i, str='';" & vbNewLine)
            sbScript.Append("   if(document.Form1.hdShipToID == null) return;" & vbNewLine)

            sbScript.Append("   if(document.Form1.hdShipToID.length == null) {" & vbNewLine)
            sbScript.Append("       str = document.Form1.hdShipToDs.value" & vbNewLine)
            sbScript.Append("		    + '~' + document.Form1.hdShipToID.value" & vbNewLine)
            sbScript.Append("		    + '~' + ( document.Form1.chkSelectPort.checked ? 1 : 0);" & vbNewLine)
            sbScript.Append("    }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("        for(i=0;i<document.Form1.hdShipToID.length;i++) {" & vbNewLine)
            sbScript.Append("				str += (IsBlank(str) ? '' : '|') " & vbNewLine)
            sbScript.Append("				    + document.Form1.hdShipToDs[i].value" & vbNewLine)
            sbScript.Append("				    + '~' + document.Form1.hdShipToID[i].value" & vbNewLine)
            sbScript.Append("				    + '~' + ( document.Form1.chkSelectPort[i].checked ? 1 : 0);" & vbNewLine)
            sbScript.Append("            }" & vbNewLine)
            sbScript.Append("    }" & vbNewLine)

            If strBtnPostBack <> "" Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   SetParentWindowValueByID('" & strHdShipToList & "', '', str);" & vbNewLine)
                    sbScript.Append("   SetParentWindowAttributeByID('" & strBtnPostBack & "', '', 'click', '');" & vbNewLine)
                Else
                    sbScript.Append("   SetParentValueByID('" & strHdShipToList & "', '', str);" & vbNewLine)
                    sbScript.Append("   SetParentAttributeByID('" & strBtnPostBack & "','','click','');" & vbNewLine)
                End If
                sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '500~250'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', 'Select Port'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(500, 250, true); " & vbNewLine)
                End If
            End If
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace

