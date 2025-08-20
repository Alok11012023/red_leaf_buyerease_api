<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EDIXAllocationHelp.aspx.vb" Inherits="BuyerEaseBH.EDIXAllocationHelp" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />	
    <title>Electronic Data Interchange</title>
	<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
<form id="Form1" method="post" runat="server">
    <asp:ScriptManager id = "smUpdate" runat="server"></asp:ScriptManager>
    <asp:UpdatePanel ID="pnlAllocateHelp" runat="server">
        <ContentTemplate>
            <table cellpadding="2" cellspacing="0" width="100%" border="0">
		        <tr class="GroupHead" style="height:22">
			        <td nowrap align="left" colspan="2">
                        &nbsp;<asp:Literal ID="ltlFormCaption" runat="server"></asp:Literal>
                    </td>
			        <td noWrap align="right">
				        <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="width: 60px; height: 20px" onclick=javascript:jsC1Window_Hide('<%=sC1Win%>') />&nbsp;
			        </td>
		        </tr>
		        <tr  height='24' id="trErrorMsg" runat="server">
			        <td align="left" colspan="3" valign="top" class="BorderLeft BorderBottom">&nbsp;
				        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			        </td>
		        </tr>
				<tr>
					<td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">&nbsp;<a href="javascript:CallForms('TEAMNAV','01')" id="aMRTeam" class="AncHomePage"><%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))%></a>
					&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboMRTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="True" ></asp:dropdownlist>
                        <asp:Literal ID="ltlMRTeam" runat="server" />
					</td>			
				</tr>

				<tr id="trTeam" runat="server">
					<td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">&nbsp;<a href="javascript:CallForms('TEAMNAV','99')" id="aTeam" class="AncHomePage">Team</a>&nbsp;
					&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="41" AutoPostBack="True" ></asp:dropdownlist>
                        <asp:Literal ID="ltlTeam" runat="server" />
					</td>	
				</tr>

				<tr id="trCompany" runat="server">
					<td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">&nbsp;<a href="javascript:CallForms('COM','91')" id="aCompany" class="AncHomePage">Company</a>&nbsp;
					&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboCompany" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" ></asp:dropdownlist>
                        <asp:Literal ID="ltlCompany" runat="server" />
					</td>			
				</tr>

				<tr id="trQR" runat="server">
					<td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">&nbsp;<a href="javascript:CallForms('TEAMNAV','03')" id="aQR" class="AncHomePage"><%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) %></a>
					&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboQR" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" ></asp:dropdownlist>
                        <asp:Literal ID="ltlQR" runat="server" />
					</td>			
				</tr>

				<tr id="trLR" runat="server">
					<td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">&nbsp;<a href="javascript:CallForms('TEAMNAV','02')" id="aLR" class="AncHomePage"><%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) %></a>
					&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboLR" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" ></asp:dropdownlist>
                        <asp:Literal ID="ltlLR" runat="server" />
					</td>			
				</tr>

				<tr id="trQPA" runat="server">
					<td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">&nbsp;<a href="javascript:CallForms('TEAMNAV','04')" id="aQPA" class="AncHomePage"><%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) %></a>
					&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboQPA" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" ></asp:dropdownlist>
                        <asp:Literal ID="ltlQPA" runat="server" />
					</td>			
				</tr>
                
				<tr id="trMSD" runat="server">
					<td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">&nbsp;<a href="javascript:CallForms('TEAMNAV','12')" id="aMSD" class="AncHomePage">M S D</a>
					&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboMSD" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" ></asp:dropdownlist>
                        <asp:Literal ID="ltlMSD" runat="server" />
					</td>			
				</tr>
                
				<tr id="trTest" runat="server">
					<td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">&nbsp;<a href="javascript:CallForms('TEAMNAV','21')" id="aTest" class="AncHomePage"><%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~21"))%></a>
					&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboTest" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" ></asp:dropdownlist>
                        <asp:Literal ID="ltlTest" runat="server" />
					</td>			
				</tr>

               <tr id="trVendor" runat="server">
				    <td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">
                    &nbsp;<a href="javascript:CallForms('ASSONAV','02')" class="AncHomePage">Vendor</a>&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<input type ="hidden" runat = "server"  id = "hdVendorID" name = "hdVendorID" />
                        <input type="text" runat = "server" id="hdVendor" name="hdVendor" class="inputNoBorder" style="width:90%" readonly="readonly"  />
                        <img style="CURSOR: pointer" runat ="server" id = "imgVendorHelp" name="imgVendorHelp" alt="Select Vendor" />
					</td>
				</tr>

               <tr id="trProductionRoute" runat="server">
					<td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">
                    &nbsp;<a href="javascript:CallForms('TNA')" id="a1" class="AncHomePage">Production Route</a>&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
                        <asp:dropdownlist id="cboProductionRoute" runat="server" Height="22" Width="100%" Font-Size="X-Small" AutoPostBack="False" ></asp:dropdownlist>
                        <asp:Literal ID="ltlProductionRoute" runat="server" />                      
					</td>			
				</tr>
               <tr id="trPOLevel" runat="server">
				    <td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom">&nbsp;<a href="javascript:CallForms('TEAMNAV','04')" class="AncHomePage">PO Level</a>&nbsp;
					</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboPOLevel" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" ></asp:dropdownlist>
                        <asp:Literal ID="ltlPOLevel" runat="server" />
					</td>
				</tr>

                <tr id="trStatus" runat="server">
				    <td nowrap width='10%' align="left" class="BorderLeft BorderRight BorderBottom questext2 Bold">&nbsp;Status&nbsp;</td>
					<td nowrap width='90%' colspan="2" class="BorderRight BorderBottom questext2"> 
                        <asp:RadioButtonList ID="rdlStatus" runat="server" CssClass="questext2" RepeatDirection="Horizontal" />
                        <input type="hidden" id="hdStatus" name="hdStatus" runat="server" value="0" />
					</td>
				</tr>

				<tr id="trSubmit" runat="server">
				    <td nowrap colspan="3" align="center">&nbsp;
                        <input type="submit" name="btnSubmit" id="btnSubmit" value="Allocate" runat="server" class="InputButtonBorder XXSmall" style="HEIGHT: 20px"/>
					</td>
				</tr>

			    <tr><td nowrap colspan="3" class="FourPX">&nbsp;</td></tr>
			    <tr>
			        <td align="left" colspan="3" valign="top" class="silver XXSmall BorderPageBottom">
					    &nbsp;Use the above links to navigate to the respective masters and add particular(s).<br />
					    &nbsp;Refresh the page to proceed further.
				    </td>
			    </tr>
            </table>
        </ContentTemplate>
    </asp:UpdatePanel>
 </form>
</body>
</html>
