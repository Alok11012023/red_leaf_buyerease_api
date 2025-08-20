<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MailingListMapping" CodeFile="MailingListMapping.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMailingListMapping" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-left:0; margin-right:0; margin-top:0; margin-bottom:0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
		
		//-----Validations------------------------------------------
	function callSubmit()					
		{	
            var jCount = 0;
            
	        jCount += CheckCombo(document.Form1.cboEmail);
	        jCount += CheckCombo(document.Form1.cboMobile);
	        jCount += CheckCombo(document.Form1.cboFax);

			if(jCount < 1)
				{
					alert("Please specify column that contains Email Address, Mobile, or Fax!");
					return false;
				}

			return true;
		}
		
	function CheckCombo(objCob)
	    {
	        if(objCob != null)
	            {
	                if(getNumeric(objCob.value) > 0) return 1;
	            }
	        return 0;
		}
		
		//----------------------------------------------------------
		function SetFieldDelimiter()
		    {
		        document.Form1.txtFieldDelimiter.readOnly = getNumeric(document.Form1.cboFieldDelimiter.value) != 9;
		        document.Form1.txtFieldDelimiter.style.backgroundColor = ( (getNumeric(document.Form1.cboFieldDelimiter.value) != 9) ? "white" : "lightyellow");
		        if(getNumeric(document.Form1.cboFieldDelimiter.value) == 9) document.Form1.txtFieldDelimiter.focus();
		    }
		//----------------------------------------------------------
		function back()
			{
				window.close();
			}	
		function pload()
			{
				if(document.Form1.cboFieldDelimiter != null) document.Form1.cboFieldDelimiter.focus();
				<%
				    If intSuccess = 1 Then
				        Response.write("alert('The contacts are uploaded');" & vbNewLine)
                        Response.write("parent.location = 'MailingListEntry.aspx?OptionID=" & strOptionID & "&pRowID=" & strMailingListID & "';" & vbNewLine)
				    End If
				%>
			}

        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="6">&nbsp;Mailing List - Mapping&nbsp;</td>
					<td nowrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnBack" TabIndex='70'/>
						&nbsp;
					</td>
				</tr>

				<!-- ======= Mailing List Details ================================================================-->
				<tr height="22">
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Name&nbsp;</td>
					<td width="58%" nowrap colspan='3' class="BorderRight BorderBottom">
						<%Response.Write("" & Replace(dtHdr.Rows(0).Item("MailingListName"), "'", "&#39;") & "")%>
					</td>
					<td width="40%" nowrap colspan='3' class="BorderRight BorderBottom">
						<%Response.Write("" & Format(dtHdr.Rows(0).Item("NoOfContacts"), "##,##0") & " Contacts")%>
					</td>
                </tr>
				<!-- =============================================================================================-->

				<!-- ======= File Details ========================================================================-->
				<tr height="22">
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;File&nbsp;</td>
					<td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
						<%Response.Write("" & Replace(strParseFile, "'", "&#39;") & "")%>
					</td>
					<td width="20%" nowrap rowspan='2' valign="middle" align="center" class="BorderRight BorderBottom">
						<input id="btnParse" class="InputButtonBorder XXSmall" style="width: 100px;height: 22px" type="button" value="Parse File" name="btnParse" runat="server" TabIndex='29' />
					</td>
				</tr>

				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Field Delimiter&nbsp;</td>
					<td width="18%" nowrap class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboFieldDelimiter" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="1" onchange='SetFieldDelimiter()' ></asp:dropdownlist>
					</td>
					<td width="20%" nowrap class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtFieldDelimiter' name='txtFieldDelimiter' type='text' maxlength='4' value='" & Trim(Replace(dtHdr.Rows(0).Item("FieldDelimiterChar"), "'", "&#39;")) & "' " & IIf(cboFieldDelimiter.SelectedValue = 9, "", " readonly ") & " class='InputNoBorder' style='width:60px' TabIndex='12'>")%>
					</td>
					<td width="40%" colspan='3' nowrap class="BorderRight BorderBottom">
						<%
						    Response.Write("<input type='radio' name='rdHeaderRow' id='rdHeaderRow' value='0' " & IIf(dtHdr.Rows(0).Item("HeaderRow") = 0, " checked ", "") & " onclick='SetRadioValue(this.value, document.Form1.hdHeaderRow)' tabindex='21' />")
						    Response.Write("Header Row&nbsp;&nbsp;&nbsp;")
						    Response.Write("<input type='radio' name='rdHeaderRow' id='rdHeaderRow' value='1' " & IIf(dtHdr.Rows(0).Item("HeaderRow") = 1, " checked ", "") & " onclick='SetRadioValue(this.value, document.Form1.hdHeaderRow)' tabindex='22' />")
						    Response.Write("No Header Row")
						    Response.Write("<input type='hidden' name='hdHeaderRow' id='hdHeaderRow' value='" & IIf(dtHdr.Rows(0).Item("HeaderRow") = 1, "1", "0") & "' />")
						%>
					</td>
				</tr>
			    <tr><td nowrap colspan='7' class="BorderLeft BorderRight BorderBottom FourPX">&nbsp;</td></tr>
				<!-- =============================================================================================-->

			    <!-- ======= Map Fields ==========================================================================-->
			    <%If intNoOfColumns > 0 Then%>
			    <tr class="GroupHead" height="22">
				    <td nowrap align="left" colspan="7">&nbsp;Map Fields&nbsp;</td>
				</tr>

				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Name&nbsp;</td>
					<td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboName" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="31"></asp:dropdownlist>
					</td>
					<td width="20%" nowrap rowspan='5' valign="middle" align="center" class="BorderRight">
						&nbsp;
					</td>
			    </tr>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Organization&nbsp;</td>
					<td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboCompany" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="32"></asp:dropdownlist>
					</td>
					<td width="20%" nowrap rowspan='5' valign="middle" align="center" class="BorderRight">
						&nbsp;
					</td>
			    </tr>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Email&nbsp;</td>
					<td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboEmail" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="33"></asp:dropdownlist>
					</td>
			    </tr>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Phone&nbsp;</td>
					<td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboPhone" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="34"></asp:dropdownlist>
					</td>
			    </tr>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Mobile&nbsp;</td>
					<td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboMobile" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="35"></asp:dropdownlist>
					</td>
			    </tr>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Fax&nbsp;</td>
					<td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboFax" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="36"></asp:dropdownlist>
					</td>
			    </tr>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Address&nbsp;</td>
					<td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboAddress" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="37"></asp:dropdownlist>
					</td>
			    </tr>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Description&nbsp;</td>
					<td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboDescription" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="38"></asp:dropdownlist>
					</td>
			    </tr>
				<!-- =============================================================================================-->

			    <!-- ======= Act =================================================================================-->
			    <tr>
				    <td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Action&nbsp;</td>
				    <td width="78%" nowrap colspan='5' class="BorderRight BorderBottom">
					    <%
						    
					        Response.Write("<input type='radio' name='rdAppendRow' id='rdAppendRow' value='0'  " & IIf(dtHdr.Rows(0).Item("AppendRow") = 0, " checked ", "") & " " & IIf(dtHdr.Rows(0).Item("NoOfContacts") > 0, " ", " disabled ") & " onclick='SetRadioValue(this.value, document.Form1.hdAppendRow)' tabindex='41' />")
					        Response.Write("Append&nbsp;&nbsp;&nbsp;")
					        Response.Write("<input type='radio' name='rdAppendRow' id='rdAppendRow' value='1' " & IIf(dtHdr.Rows(0).Item("AppendRow") = 1, " checked ", "") & " " & IIf(dtHdr.Rows(0).Item("NoOfContacts") > 0, " ", " disabled ") & " onclick='SetRadioValue(this.value, document.Form1.hdAppendRow)' tabindex='42' />")
					        Response.Write("Overwrite")
					        Response.Write("<input type='hidden' name='hdAppendRow' id='hdAppendRow' value='" & IIf(dtHdr.Rows(0).Item("AppendRow") = 1, "1", "0") & "' />")
                        %>
				    </td>
					<td width="20%" nowrap valign="middle" align="center" class="BorderRight BorderBottom">
					    <input id="btnUpdate" class="InputButtonBorder XXSmall" style="width: 120px;height: 22px" type="submit" value="Import Data" name="btnUpdate" runat="server" TabIndex='69' />
					</td>
			    </tr>
			    <%End If%>
			    <!-- =============================================================================================-->
                <%If lblErrorMsg.visible Then %>
			        <tr>
				        <td align="left" colspan='7' valign="top" class="BorderLeft BorderBottom">&nbsp;
					        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
				        </td>
			        </tr>
                <%End If %>

				<tr><td nowrap class="BorderPageBottom BorderLeft BorderRight FourPX" colspan="7">&nbsp;</td></tr>
			</table>	
		</form>
	</body>
</HTML>
