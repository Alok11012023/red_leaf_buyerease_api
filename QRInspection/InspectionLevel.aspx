<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InspectionLevel" CodeFile="InspectionLevel.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrInspLevel" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
            <table cellspacing="0" cellpadding="2" width="100%" border="0">
                <tr class="GroupHead" height="22">
                    <td noWrap width='90%' align="left" colspan='5'><a name="Top">&nbsp;Inspection Level</a>&nbsp;</td>
                    <td noWrap align="right">
                        <input id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:CloseME()" type="button" value="Exit" TabIndex='76' />&nbsp;
                    </td>
                </tr>

                <%If lblErrorMsg.Visible Then %>
                    <tr>    
                        <td noWrap align="left" colspan="6" class="BorderBottom">
                            <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
                        </td>
                    </tr>
                <%End If %>
            
                <tr>
                     <td colspan='2' class="BorderLeft BorderRight" width='65%'>
                        <%Response.Write("<input type='text' id='txtInspLevel' name='txtInspLevel' value='" & Replace(Trim(dtHdr.Rows(0).Item("InspDescr")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readOnly ") & " class='InputNoBorder Bold' style='width:100%' maxlength='100' TabIndex='1' />")%>
                     </td>
                     <td nowrap class="BorderRight" width='1%'>&nbsp;Short Name</td>
                     <td class="BorderRight" width='19%'>
                        <%Response.Write("<input type='text' id='txtinspAbbrv' name='txtinspAbbrv' value='" & Replace(Trim(dtHdr.Rows(0).Item("InspAbbrv")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readOnly ") & " class='InputNoBorder' style='width:100%' maxlength='10' TabIndex='2' />")%>
                     </td>
                     <td nowrap class="BorderRight" width='5%'>
                        <%Response.Write("<input type='checkbox' id='chkIsDefault' name='chkIsDefault' value='1' " & IIf(Val(dtHdr.Rows(0).Item("IsDefault")) > 0, "checked", "") & " " & IIf(intMode > 0, "", " readOnly ") & " />")%>
                        <a class="questext2" href="javascript:SetCheckBoxByID('chkIsDefault','',true);" >Is Default</a>
                     </td>
                    <td nowrap align="right" class="BorderRight" width='10%'>
                        <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type="submit" value="Update" runat="server" tabindex ='91' />
                    </td>
                </tr>

    	        <tr>
		            <td valign="top" class="BorderLeft BorderRight BorderBottom" colspan="6">
                      <table  id="InspectionLevel_Table" name="InspectionLevel_Table" cellspacing="0" cellpadding="1" width="100%" border="0" borderColor="silver">
			            </table>
	               </td>
		         </tr>   

			    <tr><td colspan='6' class='FourPx'>&nbsp;</td></tr>
			    <tr><td class="BorderPageBottom silver XXSmall Italic" height="20" colspan="6">&nbsp;<%=strAuditLog%>&nbsp;</td></tr>
            </table>
            
            <input type="hidden" id="hdILRowID" name="hdILRowID" value='<%=strpRowID%>' />
            <input id="hdCriteriaDetail" type="hidden" name="hdCriteriaDetail" />
		</form>
    </body>
</html>
