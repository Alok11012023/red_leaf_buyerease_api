<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TnAMaster" CodeFile="TnAMaster.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd"><html xmlns="http://www.w3.org/1999/xhtml">
    <head id="Head1" runat="server">
        <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
    <div runat="server">
	<script type="text/javascript" language="javascript">  

     // ------------------------ Save Details -----------------------------------------------
   	
   function SaveSubActivity(jSaActID)
        {
            
            var jSa, jSaStr='', objSaRowID, objSaActID, objSaActDs, objSaDays, objSaAssoTp;

		    objSaRowID = eval('document.Form1.hdSubActRowID'+jSaActID);
		    objSaActID = eval('document.Form1.hdSubActID'+jSaActID);
		    objSaActDs = eval('document.Form1.txtSubActDs'+jSaActID);
		    objSaDays = eval('document.Form1.txtSubActDays'+jSaActID);
		    objSaAssoTp = eval('document.Form1.cboSubActAssoType'+jSaActID);

            if(objSaRowID == null) return '';

            if(objSaRowID.length == null) {
			        jSaStr += ( IsBlank(jSaStr) ? "" : "#")
			            + objSaRowID.value +'~'+ objSaActDs.value +'~'+ objSaActID.value
			            +'~'+ objSaDays.value +'~'+ objSaAssoTp.value;
                }
                else {
                        for(jSa=0;jSa<objSaRowID.length;jSa++) {
							    jSaStr += ( IsBlank(jSaStr) ? "" : "#")
							        + objSaRowID[jSa].value +'~'+ objSaActDs[jSa].value +'~'+ objSaActID[jSa].value
							        +'~'+ objSaDays[jSa].value +'~'+ objSaAssoTp[jSa].value;
                            }
                }
            return jSaStr;
        }
	    
     // ------------------------ End - Save Details -----------------------------------------

    </script>
    </div>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
		<table cellspacing="0" cellpadding="2" width="100%" border="0">
			<tr class="GroupHead" height="22">
				<td noWrap align="left" colspan=5><a name="Top">&nbsp;<%=strActivityCalendarTypeDs%></a>&nbsp;</td>
				<td noWrap align="right">
					<input id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:CloseME()" type="button" value="Exit" TabIndex='76' />&nbsp;
				</td>
			</tr>
            <tr>
				    <td nowrap width='1%' class='BorderLeft BorderRight BorderBottom'>&nbsp;Name&nbsp;<sup>*</sup>&nbsp;</td>
				    <td nowrap width='97%' colspan='3' align='left' valign='middle' class='BorderBottom BorderRight'>
					    <%Response.Write("<input id='txtProdRoute' name='txtProdRoute' type='text' style='width:100%' maxlength='200' value='" & Replace(Trim(dtHdr.Rows(0).Item("ProdRoute")), "'", "&#39;") & "' " & IIf(dtHdr.Rows(0).Item("Status") = 3, " readonly ", "") & " class='InputNoBorder Bold' TabIndex='1' />")%>
				    </td>
				    <td nowrap width='1%' align='left' valign='middle' class='BorderBottom BorderRight'>&nbsp;Calender Days&nbsp;</td>
				    <td nowrap width='1%' align='left' valign='middle' class='BorderBottom BorderRight'>
					    <%Response.Write("<input id='txtCDays' name='txtCDays' type='text' style='width:50px%;text-Align:Right' maxlength='4' value='" & Val(dtHdr.Rows(0).Item("CalenderDays")) & "' " & IIf(dtHdr.Rows(0).Item("Status") = 3, " readonly ", "") & " onblur='checkInteger(this,0)' class='InputNoBorder' TabIndex='2' />")%>
				    </td>
	           </tr>
            <% If IsBaseMaterialApplicable Then %>
    		    <tr>    
				    <td nowrap width='1%' class='BorderLeft BorderRight BorderBottom'>
    				    <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "140" & Chr(34) & "," & Chr(34) & "02" & Chr(34) & ")'>Base Material</a>", "Base Material")%></td>
				    <td noWrap align="left" colspan="3" class="BorderBottom">
				        <asp:dropdownlist id="cboBase" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="3"></asp:dropdownlist>
		            </td>
				    <td noWrap align="left" colspan="2" class="BorderRight BorderBottom">&nbsp;</td>
			    </tr>	
            <%End If%>
		</table>
		<%
		    DisplayActivity()

            ' -- Audit Log --------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr><td colspan='6' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
            Response.Write("<td nowrap align='Right' class='BorderPageBottom silver XXSmall' height='20'>&nbsp;")
            Response.Write("<a class='Questions' href='#Top'>Top</a>")
            Response.Write("</td>")
            Response.Write("</tr>")
		    Response.Write("</table>")
            ' ---------------------------------------------------------------
	    %>
        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
	    <div style="display: none">
		    <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type= "submit" value="Update" runat="server" tabindex ='71' />
		    <input type="submit" id="btnCopy" class="InputButtonBorder XXSmall" value='Save As' runat='server' name="BtnCopy" />
		    <input type="submit" id="btnApprove" class="InputButtonBorder XXSmall" value='Approve' runat='server' name="btnApprove" />
		    <input type="submit" id="btnRework" class="InputButtonBorder XXSmall" value='Rework' runat='server' name="btnRework" />
	    </div>
    </form>
</body>
</html>
