<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UploadFile" CodeFile="UploadFile.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaster" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>
<body onload="javascript:pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" encType="multipart/form-data" runat="server" >
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>
		    <table cellSpacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap colspan="2" align="left" >&nbsp;<%="Enclosures " & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString)) %>&nbsp;</td>
					<td nowrap colspan="2" align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnBack" /> &nbsp;
					</td>
				</tr>
				<tr>
				    <%If cboFileType.visible Then %>
				        <td nowrap width="1%" align="left" nowrap class="BorderTop questext2">&nbsp;File Type&nbsp;</td>
				        <td nowrap align="left"  class="BorderTop" >&nbsp;
				            <asp:dropdownlist id="cboFileType" runat="server" Height="22" Width="200px" CssClass="InputBorder questext2 Bold" ></asp:dropdownlist>&nbsp;
					    </td>
				    <%Else %>
				        <td align="left" nowrap colspan='2' class="" >&nbsp;</td>
				    <%End If %>
				    <td nowrap width="1%" colspan="2" align="right" class="">&nbsp;
						<input id="btnUpload" class="InputButtonBorder XXSmall" style="width: 50px; height: 20px" type="submit" value="Update" name="btnUpload" runat="server" />
					&nbsp;</td>
				</tr>
				<tr>
				    <td nowrap width="1%" align="left" class="BorderTop BorderBottom questext2">&nbsp;Title&nbsp;</td>
				    <td nowrap align="left"  class="BorderTop BorderBottom" >&nbsp;
				       <%Response.Write("<input id='txtTitle' name='txtTitle' type='text' maxLength='50' value='' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:96%' />")%> 
					</td>
					<td nowrap width="1%" colspan="2" align="right" class="BorderBottom">&nbsp;
						<input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall" onchange='PopulateTitle()' style="width:75px; height: 20px" />&nbsp;
					</td>
				</tr>
				<tr>
					<td align="center"  nowrap valign="middle"  colspan="4" class="BorderPageBottom">
					<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
				</tr>
			</table>
			<input type="hidden" name="hidsub">
            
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
