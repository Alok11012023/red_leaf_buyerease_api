<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GenDetail" CodeFile="GenDetail.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
    </head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <script type="text/javascript">
        function OpenActivityTemplateHelp(sActivityCalendarType) {
            var sBaseMaterialID, sSearchOn;

            sBaseMaterialID = GetValueByID('hdTnaTemp');
            sSearchOn = "ISNULL(Tna.BaseMat,'') in ('" + sBaseMaterialID + "','') And Tna.ActivityCalendarType=" + sActivityCalendarType + "";

            if (sActivityCalendarType > 0) {
                jsOpenHelp('229', 'hdSTTna', 'hdSTTnaID', '', sSearchOn, -1, 1);
            }
            else {
                jsOpenHelp('229', 'hdTna', 'hdTnaID', '', sSearchOn, -1, 1);
            }
        }
        

    </script>
		<form id="Form1" method="post" encType="multipart/form-data" runat="server">
			<table cellspacing="0" cellpadding="2" width="100%" border="0" align="center">
				<tr class="GroupHead" height="22">
					<td align="left" colspan="2"><%=strHeading%></td>
				</tr>
				<%if txtname.visible = true then %>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left" valign="middle">
						    <asp:label id="lblName" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="20px" Width="155px">Name</asp:label>
					    </td>
				        <td width='90%' class="BorderRight" align="left" valign="middle">
					        <input id="txtName" onblur="checkformat(this)" class="InputText" style="width: 286px;" type="text" name="txtName" runat="server" />
					    </td>
				    </tr>
				<%end if%>
				<%if txtAbbrv.visible = true then %>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left" valign="middle">
						    <asp:label id="lblAbbrv" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="19px" Width="155px">Abbrv.</asp:label>
					    </td>
				        <td width='90%' class="BorderRight" align="left" valign="middle">
						    <input id="txtAbbrv" onblur="checkformat(this)" class="InputText" style="width: 118px;"
							    type="text" name="txtAbbrv" runat="server">
					    </td>
				    </tr>
				<%end if%>

                

				<%if cboType.Visible then %>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left" valign="middle">
					        <%if strGenID = "020" then%>
                                <%=IIf(CommonFxn.User.ContactType < 1, "<a style=Width='155px' class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "015" & Chr(34) & ")'>Category</a>", "Category")%>
					        <%Elseif strGenID = "035" then%>
					            <%=IIf(CommonFxn.User.ContactType < 1, "<a style=Width='155px' class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "020" & Chr(34) & ")'>Sub-Category</a>", "Sub-Category")%>
                            <%Elseif strGenID = "315" then%>
					            <%= IIf(CommonFxn.User.ContactType < 1, "<a style=Width='155px' class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "035" & Chr(34) & ")'>Product</a>", "Product")%>
					        <%Else%>
					            <asp:label id="lblType" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="19px" Width="155px">Type</asp:label>
					        <%End if %>
				        </td>
			            <td width='90%' class="BorderRight" align="left" valign="middle">
			                <asp:dropdownlist id="cboType" runat="server" Height="22px" Width="286px"></asp:dropdownlist>
					    </td>
				   </tr>
				<%end if%>
				<%If cboType1.Visible Then%>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left" valign="middle">
					        <%If strGenID = "035" Then%>
                                <%= IIf(CommonFxn.User.ContactType < 1, "<a style=Width='155px' class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "TNAMASTERNAV" & Chr(34) & "," & Chr(34) & "21" & Chr(34) & ")'>PO Track</a>", "PO Track")%>
					        <%Else%>
					            <asp:label id="lblType1" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="19px" Width="155px">Type</asp:label>
					        <%End if %>
				        </td>
			            <td width='90%' class="BorderRight" align="left" valign="middle">
			                <asp:dropdownlist id="cboType1" runat="server" Height="22px" Width="286px"></asp:dropdownlist>
					    </td>
				   </tr>
				<%end if%>
          
				<%If cboType3.Visible Then%>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left" valign="middle">
					        <%If strGenID = "035" Then%>
                                <%=IIf(CommonFxn.User.ContactType < 1, "<a style=Width='155px' class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "TNAMASTERNAV" & Chr(34) & "," & Chr(34) & "10" & Chr(34) & ")'>Sample Track</a>", "Sample Track")%>
					        <%Else%>
					            <asp:label id="lblType3" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="19px" Width="155px">Type</asp:label>
					        <%End if %>
				        </td>
			            <td width='90%' class="BorderRight" align="left" valign="middle">
			                <asp:dropdownlist id="cboType3" runat="server" Height="22px" Width="286px"></asp:dropdownlist>
					    </td>
				   </tr>
				<%end if%>
				<%if txtlength.visible or txtwidth.visible or txtheight.visible or cboType2.Visible then %>
				<tr>
				<td width='10%' class="BorderLeft" align="left" valign="middle">
						<%if cboType2.Visible then %>
						     <%if strGenID = "140" or strGenID = "035" then%>
						        <%=IIf(CommonFxn.User.ContactType < 1, "<a style=Width='155px' class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "050" & Chr(34) & ")'>Unit</a>", "Unit")%>
						     <%Else%>
						        <asp:label id="lblType2" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="19px" Width="155px">Dimension</asp:label>
					         <%end if%>
                       <%end if%>
						<%if txtlength.visible then %>
						<asp:label id="lblLength" runat="server" Font-Names="Verdana,Arial" Font-Size="XX-Small" ForeColor="Black"
							Height="16px" Width="42px">Length</asp:label>&nbsp; <input id="txtLength" onblur="checkformat(this, 1)" class="InputText" style="font-size: x-small; width: 51px; font-family: Verdana, Arial;"
							type="text" size="3" name="txtLength" runat="server">&nbsp;
						<%end if%>
						<%if txtwidth.visible then %>
						<asp:label id="lblWidth" runat="server" Font-Names="Verdana,Arial" Font-Size="XX-Small" ForeColor="Black"
							Height="16px" Width="33px">Width</asp:label>&nbsp; <input id="txtWidth" onblur="checkformat(this,1)" class="InputText" style="width: 51px;"
							type="text" size="3" name="txtWidth" runat="server">&nbsp;
						<%end if%>
						<%if txtheight.visible then %>
						<asp:label id="lblHeight" runat="server" Font-Names="Verdana,Arial" Font-Size="XX-Small" ForeColor="Black"
							Height="16px" Width="38px">Height</asp:label>&nbsp; <input id="txtHeight" onblur="checkformat(this)" class="InputText" style="width: 53px;"
							type="text" size="3" name="txtHeight" runat="server">
						<%end if%>
                </td>
			    <td width='90%' class="BorderRight" align="left" valign="middle">
						<%if cboType2.Visible then %>
						<asp:dropdownlist id="cboType2" runat="server" Font-Names="Verdana" Font-Size="X-Small"
							width="286px"></asp:dropdownlist>
						<%end if%>
				</td>
				</tr>
				<%end if%>
				<%if hdText.visible then %>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left">
						    <asp:label id="lblText" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="19px" Width="155px">Department</asp:label>
			            </td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
							<input id="hdText" class="InputText" style="WIDTH: 201px; HEIGHT: 22px" onfocus="calldept()" type="text" name="hdText" runat="server" readonly>&nbsp;
							<IMG id="imgFile" style="WIDTH: 16px; CURSOR: pointer; HEIGHT: 18px" onclick="OpenForm()" src="../../SysImages/file.gif" name="imgFile" runat="server">
					    </td>
				    </tr>
				<%end if%>
				<%if inpFileUp.visible = true then %>
				<tr>
					<td width='10%' class="BorderLeft" align="left" valign="middle">
						<asp:label id="lblFile" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black"
							Height="19px" Width="155px">File Name</asp:label>
		            </td>
	                <td width='90%' class="BorderRight" align="left" valign="middle">
						<input id="txtFile" onblur="checkformat(this)" class="InputText" style="width: 193px;" type="text" name="txtFile" runat="server" readonly />
						<input id="inpFileUp" style="BORDER-RIGHT: medium none; BORDER-TOP: medium none; BORDER-LEFT: medium none; WIDTH: 70px; CURSOR: pointer; BORDER-BOTTOM: medium none; FONT-FAMILY: Arial, Verdana" type="file" onchange="putfilepath()" size="1" name="inpFileUp" runat="server" />
						<IMG id="imgPreview" style="CURSOR: pointer" onclick="ViewDocs()" src="../../SysImages/icon_preview.gif" name="imgPreview" runat="server" height="22" width="19" />
					</td>
				</tr>
				<%end if%>
              
              
				<%if txtWeight.visible = true then %>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left">
						    <asp:label id="lblWeight" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="19px" Width="155px">Tear Weight</asp:label>
			            </td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
						    <input id="txtWeight" onblur="checkformat(this)" class="InputText" style="width: 96px;" type="text" size="10" name="txtWeight" runat="server" />
							</td>
				    </tr>
				<%end if%>
                 <% 'Currency Conversion For GMax By Deepak(13July15)
                    If cboType2.Visible And (strGenID = "585" Or strGenID = "586" Or strGenID = "591" Or strGenID = "590") Then
                        Response.Write("<tr height='22px'> <td width='10%' class='BorderLeft' align='left' valign='middle'>Local Currency</td>")
                        Response.Write(" <td width='90%' class='BorderRight' align='left' valign='middle'>")
                        Response.Write(CommonFxn.Company.Company("LCurrencyDs"))
                        Response.Write("</td>")
                        Response.Write(" </tr>")
                        If Val(txtConversion.Value) = 0 Then txtConversion.Value = "1"
                        FrontObject.FindDropDown(cboType2, CommonFxn.Company.Company("LCurrencyID"))
                    End If
                 %>
                <%If txtConversion.Visible = True Then%>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left">
						    <asp:label id="lblConversion" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="19px" Width="155px">Tear Conversion</asp:label>
			            </td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
						    <input id="txtConversion" onblur="checkformat(this)" class="InputText" style="width: 96px;" type="text" size="10" name="txtConversion" runat="server" />
							</td>
				    </tr>
				<%end if%>

				<%if txtaddress.visible = true then %>
    				<tr>
					    <td width='10%' class="BorderLeft" align="left">
						    <asp:label id="lblAddress" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="68px" Width="155px">Address</asp:label>
			            </td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
							<TEXTAREA id="txtAddress" class="InputText'" style="WIDTH: 286px; HEIGHT: 71px" name="txtAddress" rows="4" cols="32" runat="server"></TEXTAREA>&nbsp;</td>
				    </tr>
				<%end if%>
				<%if Chksize.visible = true then %>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left">&nbsp;</td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
					        <asp:checkbox id="chkSize" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="22px" Text="Size Applicable"></asp:checkbox>&nbsp;
					    </td>
				    </tr>
				<%end if%>
				<%if chkColor.visible = true then %>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left">&nbsp;</td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
					        <asp:checkbox id="chkColor" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="22px" Text="Color Applicable"></asp:checkbox>&nbsp;
					    </td>
				    </tr>
				<%end if%>
				<%if chkSizeGroup.visible = true then %>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left">&nbsp;</td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
					        <asp:checkbox id="chkSizeGroup" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="22px" Text="Size Group Applicable"></asp:checkbox>
					    </td>
				    </tr>
				<%end if%>
				<%if chk4.visible = true then %>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left">&nbsp;</td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
					        <asp:checkbox id="chk4" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="22px" Text="Checkbox 4"></asp:checkbox>
					    </td>
				    </tr>
				<%end if%>
                <%If chk5.visible = True Then%>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left">&nbsp;</td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
					        <asp:checkbox id="chk5" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="22px" Text="Checkbox 5"></asp:checkbox>
					    </td>
				    </tr>
				<%end if%>
                <%If chkAddOn.visible = True Then%>
				    <tr>
					    <td width='10%' class="BorderLeft" align="left">&nbsp;</td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
					        <asp:checkbox id="chkAddOn" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black" Height="22px" Text="chkAddOn"></asp:checkbox>
					    </td>
				    </tr>
				<%end if%>
				<%if txtIsoNo.visible = true or txtFreight.visible = true then %>
				<tr>
					<td width='10%' class="BorderLeft" align="left">
						<asp:label id="lblIsoNo" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black"
							Height="20px" Width="155px">ISO No.</asp:label>
			            </td>
		                <td width='90%' class="BorderRight" align="left" valign="middle">
							<input id="txtIsoNo" onblur="checkformat(this)" class="InputText" style="width: 96px;"
							type="text" name="txtIsoNo" runat="server">&nbsp;
						<asp:label id="lblFreight" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black"
							Height="19px" Width="125px">Freight Chrg. 40'</asp:label>&nbsp; <input id="txtFreight" onblur="checkformat(this)" class="InputText" style="width: 65px;"
							type="text" size="5" name="txtFreight" runat="server">
					</td>
				</tr>
				<%end if%>
				<%if txthandling.visible = true or txtFreightHQ.visible = true then %>
				<tr>
					<td class="BorderLeft BorderRight" align="left" colspan="2">
						<asp:label id="lblFreightHQ" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small"
							ForeColor="Black" Height="20px" Width="155px">Freight Chrg. 40'HQ</asp:label>
						<input id="txtFreightHQ" onblur="checkformat(this)" class="InputText" style="width: 86px;"
							type="text" name="txtFreightHQ" runat="server"> <IMG id="imgDate" style="cursor: pointer" onclick="GetDateCalendar()" src="../../SysImages/DateTime.gif"
							name="imgDate" runat="server">&nbsp;
						<asp:label id="lblHandling" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black"
							Height="20px" Width="129px">Handling Charges</asp:label>&nbsp; <input id="txtHandling" onblur="checkformat(this)" class="InputText" style="width: 65px;"
							type="text" size="5" name="txtHandling" runat="server">
					</td>
				</tr>
				<%end if%>
                <% If txtDate1.Visible Then%>
                                  
				    <tr>
					    <td width='10%' class="BorderLeft" align="left" valign="middle">
					       <asp:Label ID="lblDate1" runat="server"></asp:Label>
				        </td>

                        <td  width="20%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				     <table id="dtpTbl_txtDate1" name="dtpTbl_txtDate1" cellspacing="0" cellpadding="0" valign="middle" border="0">
                     <tbody><tr>
                     <td nowrap="" style="border: 0pt none transparent;" onmouseover="ShowC1DatePickerObject(this, &quot;OnMouseOver&quot;, &quot;OnMouseOver&quot;,  true, &quot;img_txtDate1&quot;, true)" onmouseout="ShowC1DatePickerObject(this, &quot;OnMouseOver&quot;, &quot;OnMouseOver&quot;,  true, &quot;img_txtDate1&quot;, false)">
                     <input type="text" id="txtDate1" name="txtDate1" maxlength="11"  onblur="javascript:ValidatingDateField(this, 0, &quot;hdRefDt&quot;, 0, 1)" class="InputText"  style="background-color: transparent; width:86px; margin-right: 2px; " runat="server" onclick="return txtDate1_onclick()" />
                        <img id="img_txtDate1" width="15" height="15" src="../../images/CalendarIcon.gif" onclick="ShowC1Calendar(&quot;img_txtDate1&quot;, &quot;txtDate1&quot;, &quot;dd-MMM-yyyy&quot;)" style="cursor: pointer; visibility: hidden;">
                        <input id="hdDate1" name="hdDate1" type="hidden" ></td>
                     </tr>
                     </tbody></table>
				</td>
				   </tr>
               
                   <%  End If%>
                <!--Section Added By Niraj Start 25 feb 2015----->
                 <%
                     If strGenID = "015" Then
                         %>
                <%
                    If cbopRoute.Visible Then
                        %>
                                  
				    <tr>
					    <td width='10%' class="BorderLeft" align="left" valign="middle">
					       <asp:Label ID="lblproute" runat="server"></asp:Label>
				        </td>
			            <td width='90%' class="BorderRight" align="left" valign="middle">
			                <asp:dropdownlist id="cbopRoute" runat="server" Height="22px" Width="286px"></asp:dropdownlist>
					    </td>
				   </tr>
                   <%  End If%>
                   <%end if%>

                    <%If strGenID = "015" Then %>

                <%If cbosRoute.Visible Then%>
                                  
				    <tr>
					    <td width='10%' class="BorderLeft" align="left" valign="middle">
					       <asp:Label ID="lblsroute" runat="server"></asp:Label>
				        </td>
			            <td width='90%' class="BorderRight" align="left" valign="middle">
			                <asp:dropdownlist id="cbosRoute" runat="server" Height="22px" Width="286px"></asp:dropdownlist>
					    </td>
				   </tr>
                   <%  End If%>
                   <%end if%>

                           <!--Section Added By Niraj End ----->


				<%if txtleave1.visible = true then %>
				<tr>
					<td class="BorderLeft BorderRight" align="left" colspan="2">
						<asp:label id="lblLeave1" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black"
							Height="20px" Width="233px">Max. Leaves Allowed per month</asp:label>&nbsp; <input id="txtLeave1" onblur="checkformat(this)" class="InputText" style="width: 44px;"
							size="2" name="txtLeave1" runat="server">
					</td>
				</tr>
				<%end if%>
				<%if txtleave2.visible = true then %>
				<tr>
					<td class="BorderLeft BorderRight" align="left" colspan="2">
						<asp:label id="lblLeave2" runat="server" Font-Names="Verdana,Arial" Font-Size="X-Small" ForeColor="Black"
							Height="20px" Width="221px">No. of Leaves per year</asp:label>&nbsp; <input id="txtLeave2" onblur="checkformat(this)" class="InputText" style="width: 44px;"
							size="2" name="txtLeave2" runat="server">
					</td>
				</tr>
				<%end if%>
                <%if txtTable11.visible = true then %>
				<tr>
					<td class="BorderLeft BorderRight" align="left" colspan="2">
						<asp:label id="lblTable00" runat="server" Font-Names="Verdana, Arial" Font-Bold="True" Font-Size="XX-Small"
							ForeColor="Black" Height="16px" Width="189px">Tolerance</asp:label>
						<asp:label id="lblTable01" runat="server" Font-Names="Verdana, Arial" Font-Bold="True" Font-Size="XX-Small"
							ForeColor="Black" Height="13px" Width="77px">Inch</asp:label>
						<asp:label id="lblTable02" runat="server" Font-Names="Verdana, Arial" Font-Bold="True" Font-Size="XX-Small"
							ForeColor="Black" Height="8px" Width="77px">cms</asp:label>
					</td>
				</tr>
				<tr>
					<td style="BORDER-RIGHT: thin solid; BORDER-LEFT: thin solid" colspan="2">
						<asp:label id="lblTable10" runat="server" Font-Names="Verdana, Arial" Font-Bold="False" Font-Size="X-Small"
							ForeColor="Black" Height="16px" Width="155px">forenoon</asp:label>&nbsp; <input id="txtTable11" onblur="checkformat(this)" class="InputText" style="width: 77px;"
							type="text" name="txtTable11" runat="server">&nbsp; <input id="txtTable12" onblur="checkformat(this)" class="InputText" style="width: 77px; "
							type="text" name="txtTable12" runat="server">&nbsp;
					</td>
				</tr>
				<tr>
					<td style="BORDER-RIGHT: thin solid; BORDER-LEFT: thin solid" colspan="2">
						<asp:label id="lblTable20" runat="server" Font-Names="Verdana,Arial" Font-Bold="False" Font-Size="X-Small"
							ForeColor="Black" Height="16px" Width="155px">afternoon</asp:label>&nbsp; <input id="txtTable21" onblur="checkformat(this)" class="InputText" style="width: 77px; "
							type="text" name="txtTable21" runat="server">&nbsp; <input id="txtTable22" onblur="checkformat(this)" class="InputText" style="width: 77px; "
							type="text" name="txtTable22" runat="server">&nbsp;
					</td>
				</tr>
				<%end if%>

				<%if lblErrorMsg.visible then%>
				<tr>
					<td class="BorderLeft BorderRight" align="left" colspan="2">
						<asp:label id="lblErrorMsg" Font-Names="Verdana,Arial" width="315px" Runat="server" Font-Bold="True"
							Font-Size="XX-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>
				<%end if%>

				<tr>
					<td class="BorderLeft BorderRight BorderBottom" align="right"  colspan="2">
						<input id="btnUpdate" name="btnUpdate" type="submit" value="Save" class="InputButtonBorder XXSmall" style="width: 0px; height: 0px;visibility:hidden  " runat="server"  tabindex="79" />
						<%If btnUpdate.Visible Then %>
						<input type="button" id="btnSave" name="btnSave" value="Save" onclick="javascript:callsubmit()" class="InputButtonBorder XXSmall" style="WIDTH: 60px;HEIGHT: 24px" tabindex="75" />&nbsp;
						<%End If %>
						<input type="button" id="btnExit" name="btnExit" value="Exit" onclick="javascript:CloseME()" class="InputButtonBorder XXSmall" style="WIDTH: 60px;HEIGHT: 24px" tabindex="76" />
					</td>
				</tr>

				<%
				    If trim(strGenID) = "025" then              ' Size Groups
				        DisplaySizeGroupDetails()
				    ElseIf Trim(strGenID) = "035" Then          ' Product Description
				        DisplayProductDescriptionDetails()
				    ElseIf trim(strGenID) = "045" then          ' Production Activity
				        DisplayProductionActivityCheckList()
                    ElseIf strGenID = "140" then                ' Material Category
				        DisplayMaterialCategory()
				    ElseIf trim(strGenID) = "180" then          ' Currency Conv.
                        DisplayCurrencyConversion()
			        ElseIf trim(strGenID) = "447" then          ' Rate List.
                        DisplayOperationRateList()
				    ElseIf strGenID = "435" Then                ' Leave
				        DisplayLeaveDetails()
				    ElseIf strGenID = "555" Then                ' Leave
				        DisplayQualityParameterOptionsDetails()
                    ElseIf strGenID = "595" Then                ' Leave
				        DisplayFitnessCheckOptionsDetails()
				    End If

				    If Trim(strGenID) = "045" Or Trim(strGenID) = "047" Then          ' Production Activity
				        DisplayActivityDelayDaysCriteira()
				    End If
				    
				    If intFormHasDate = 1 Or intFormHasTime = 1 Then
				        Response.Write("<tr>")
				        Response.Write("<td colspan='2' class='silver XXSmall Italic' valign='bottom'>")
				        If intFormHasDate = 1 Then
				            Response.Write("&nbsp;All dates are in dd-MMM-yyyy format")
				        End If
				        If intFormHasTime = 1 Then
				            Response.Write("&nbsp;All timimgs are in 24 hours format, i.e, HH:MM")
				        End If
				        Response.Write("</td>")
				        Response.Write("</tr>")
				    End If
                %>
				<tr>
					<td colspan='2' class="BorderPageBottom silver XXSmall Italic">&nbsp;<%=strAuditLog%>&nbsp;
						<input type="hidden" id="hidMainDescr" name="hidMainDescr" runat="server" />
						<input type="hidden" id="hidDirty" name="hidDirty" runat="server" />
						<input type="hidden" id="hdID" name="hdID" style="width: 0px; height: 0px" runat="server" />
						<input type="hidden" id="hdTable" name="hdTable" />
						<input type="hidden" id="hdMaterialCategory" name="hdMaterialCategory" />
						<input type="hidden" id="hdSave" name="hdSave"/>
						<input type="hidden" id="hdCurrencyConversion_Currency" name="hdCurrencyConversion_Currency" />
						<input type="hidden" id="hdRateDetail" name="hdRateDetail" />
					</td>
				</tr>
			</table>

            <!-- Add Calender -->
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"  UseEmbeddedVisualStyles="true"  CultureInfo="en-US"  ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>
            <!------------------>

            <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->

		</form>
	</body>
</html> 
