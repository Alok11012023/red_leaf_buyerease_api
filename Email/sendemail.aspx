<%@ Page Language="vb" ValidateRequest="false" AutoEventWireup="false" Inherits="BuyerEaseBH.SendEmail" CodeFile="SendEmail.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaster" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
    <script type="text/javascript">
    function LoadEditorContent()
			{
                var objFrame, objContentWin, objSetData, oPost;
            
                    objFrame =  document.getElementById('frameEditor');
                    if (objFrame != null)
                    objContentWin = objFrame.contentWindow;

                    if (objContentWin != null){
                        objSetData = objContentWin.document.getElementById('FCKeditor1');
                        oPost = objContentWin.document.getElementById('postData');

                        if (oPost != null && objSetData != null) {
                            var oEditorValue = oPost.innerHTML;
			                objSetData.innerHTML = document.Form1.txtBody.innerHTML;//.replace(/\n/g, "<br>")
                            if(oPost.innerHTML==''){
			                       oPost.innerHTML = document.Form1.txtBody.innerHTML;//.replace(/\n/g, "<br>")
                         }
                      }
				 }				
			}
    </script>
</head>
<body onload="pload()" style="margin-left:0;margin-right:0;margin-top:0;margin-bottom:0">
    <form id="Form1" method="post" runat="server">
        <table width="100%" cellspacing="0" cellpadding="2" border="0">
            <tr class="GroupHead">
                <td nowrap align="left" colspan="2" height="22">&nbsp;Send Email</td>
                <td valign="middle" nowrap align="right">&nbsp;
                    <%If btnSend.visible Then%>
                        <input id="btnSendMail" class="InputTopButton" style="width: 46px; height: 22px" onclick="javascript:SendMail()" type="button" value="Send" name="btnSendMail" />
                    <%End If%>
                    <%If intOpenMode <> 1 Then%>
                        <input id="btnbck" class="InputTopButton" style="border-left: solid 1px white; width: 46px; height: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnbck" />
                    <%End If%>
                    &nbsp;
                </td>
            </tr>
            
            <!--tr><td colspan='3' class='BorderLeft BorderRight FourPX'>&nbsp;</td></tr-->

            <!-------------------------- Email Subject ------------------------------->
            <tr height='22'>
                <td align="left" width="10%" class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Subject&nbsp;</td>
                <td align="left" width="90%" colspan='2' class='BorderRight BorderBottom questext2'>
                    <%Response.Write("<input type='text' id='txtSubject' name='txtSubject' class='InputNoBorder Bold questext2' value='" & Replace(Trim(dtMailDtl.Rows(0).Item("Subject")), "'", "&#39;") & "' style='WIDTH: 1000%' />")%>
                </td>
            </tr> 
            <!------------------------------------------------------------------------>

            <!-------------------------- Email Attachment ---------------------------->
             <% If Trim(dtMailDtl.Rows(0).Item("Attachment")) <> "" Then %>
                <tr height='22'>
                    <td align="left" width="10%" class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Attachment&nbsp;</td>
                    <td align="left" valign="top" width="90%" colspan='2' class='BorderRight BorderBottom questext2'>
                        <%Response.Write("<input type='text' id='txtAttachment' name='txtAttachment' class='InputNoBorder XXSmall' value='" & Replace(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & dtMailDtl.Rows(0).Item("Attachment"), "'", "&#39;") & "' readonly style='WIDTH: 100%' />")%>
                    </td>
                </tr> 
             <% End If %>
            <!------------------------------------------------------------------------>

            <!-------------------------- Email Body ---------------------------------->
            <tr height='22'>
                <td valign='top' class='BorderLeft BorderRight BorderBottomSilver questext2'>&nbsp;Contents&nbsp;</td>
                <td align="left" valign="top" width="90%" colspan='2' class='BorderRight BorderBottomSilver questext2'>
                    <%
                        Response.Write("<iframe id='frameEditor' src='../HTMLEditor/Editor.html' scrolling='yes' height='400' width='100%' frameborder='0' ></iframe>")
                        'Dim strValue as String
                        'strValue = Trim(dtMailDtl.Rows(0).Item("Body")) & Chr(13) & Chr(13) & "Thank you & Regards." & Chr(13) & Trim(dtMailDtl.Rows(0).Item("SenderName"))
                        'Response.Write(Replace(Replace(strValue, Chr(10), ""), Chr(13), "<br />"))
                        'Response.Write("<input type='hidden' id='txtBody name='txtBody' value='" & Replace(strValue, "'", "&#39;") & "' />")
                        Response.Write("<textarea id='txtBody' name='txtBody' class='InputNoBorder XXSmall' rows='8' style='width: 100%; display:none;'>" & Replace(Replace(Trim(dtMailDtl.Rows(0).Item("Body")), "'", "&#39;"),"<br/>",vbNewLine) & "</textarea>")
                    %>
                </td>
             </tr> 
            <!------------------------------------------------------------------------>

            <!-------------------------- Email Addresses ----------------------------->
            <%
                Response.Write("<tr><td colspan='3' class='FourPX'>&nbsp;</td></tr>")
                
                Dim strValue As String
                strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_ConfigureReport_OnDemand_NewEmailHelpIcon" & Chr(34) & ", " & Chr(34) & "img_ConfigureReport_OnDemand_AddEmailHelpIcon" & Chr(34) & ", ##SHOW##)"
                'Response.Write("<tr class='silver' onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
                'Response.Write("<td nowrap align='left' valign='middle' colspan='3' class='BorderTopSilver BorderLeftSilver'>")
                'Response.Write("&nbsp;<a id='EmailAddresses' class='questions Bold SmallCaps' href='#Top'>Send To</a>")
                'Response.Write("</td>")
                'Response.Write("</tr>")

                Response.Write("<tr class='silver' onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
                Response.Write("<td valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver' colspan='3'>")
                Response.Write("<table  id='ConfigureReport_OnEmail_Table' name='ConfigureReport_OnEmail_Table' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'>")
                Response.Write("</table>")
                Response.Write("</td>")
                Response.Write("</tr>")
                
                Response.Write("<tr>")
                Response.Write("<td colspan='3' class='FourPX'>&nbsp;")
                Response.Write("<input type='button' name='btnConfigureReport_OnEmail_AddRow' id='btnConfigureReport_OnEmail_AddRow' onclick='ConfigureReport_OnEmail_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
                Response.Write("<input type='hidden' name='hdConfigureReport_OnEmail_AddRowDs' id='hdConfigureReport_OnEmail_AddRowDs' />")
                Response.Write("<input type='hidden' name='hdConfigureReport_OnEmail_AddRowID' id='hdConfigureReport_OnEmail_AddRowID' />")
                Response.Write("<input type='hidden' name='hdConfigureReport_OnEmail_Save' id='hdConfigureReport_OnEmail_Save' />")
                Response.Write("</td>")
                Response.Write("</tr>")
			%>
            <!------------------------------------------------------------------------>
            
            <!-------------------------- Error Message ------------------------------->
            <% If lblErrorMsg.Visible Then %>
                <tr>
                    <td align="left" valign="top" colspan='3'>
                        <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:Label>
                    </td>
                </tr> 
             <% End If %>
             <!------------------------------------------------------------------------>

            <!-------------------------- Send Mail ----------------------------------->
            <tr>
                <td nowrap colspan="3" align="center" valign="bottom">
                    <input id='btnSend' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' runat="server" type="submit" value='Send' name='btnSend' tabindex='91' />&nbsp;
                    <input id='btnExit' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type="button" value='Exit' name='btnExit' tabindex='92' onclick="javascript:CloseME()" />
                </td>
            </tr>
            <!------------------------------------------------------------------------>

            <!-------------------------- Audit Detail --------------------------------->
            <tr><td colspan="3" class="Fourpx">&nbsp;</td></tr>
            <tr>
                <td colspan="3" class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
            </tr>
             <!------------------------------------------------------------------------>
        </table>
    </form>
</body>
</html>
