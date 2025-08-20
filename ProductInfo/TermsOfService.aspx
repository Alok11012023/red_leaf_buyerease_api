<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TermsOfService" CodeFile="TermsOfService.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
     <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>
<body>
	<form id="Form1" name="contact" method="post" runat="server">
     <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

		<div id='TermsOfServicePage'>
        <br />
        <!--==================== TOS Contents ====================================================================-->
        <table cellspacing="0" cellpadding="2" align="center" width="540px" border="0" class="Border silver" runat="server" id="tblTOS_Content">
           <!------ Subject ------------------------------------------------>            
            <tr>
                <td width="1%">&nbsp;&nbsp;&nbsp;</td>
                <td nowrap width="1%" align="right" class="GroupHead" height="22" runat="server" id="tdContentNo">&nbsp;</td>
                <td nowrap align="left" colspan="3" class="GroupHead" height="22" runat="server" id="tdContentSubject">&nbsp;</td>
                <td width="1%">&nbsp;&nbsp;&nbsp;</td>
            </tr>
             <!--------------------------------------------------------------->

            <!------ Body --------------------------------------------------->
            <tr>
                <td width="1%">&nbsp;&nbsp;&nbsp;</td>
                <td nowrap width="1%" align="right" class="">&nbsp;</td>
                <td align="left" colspan="3" class="justify" runat="server" id="tdContentBody">&nbsp;</td>
                <td width="1%">&nbsp;&nbsp;&nbsp;</td>
            </tr>
            <!--------------------------------------------------------------->
        </table>
        <!--==================== END - TOS Contents ==============================================================-->

        <table cellspacing="0" cellpadding="2" align="center" width="780px" border="0" class="Border silver" runat="server" id="tblTOS_TOC">

            <!------ Terms Of Service Header -------------------------------->
            <tr><td colspan="6" class="FourPX">&nbsp;</td></tr>
            <tr>
                <td width="1%">&nbsp;&nbsp;&nbsp;</td>
                <td nowrap align="center" colspan="4" class="GroupHead" height="22">Terms Of Service&nbsp;</td>
                <td width="1%">&nbsp;&nbsp;&nbsp;</td>
            </tr>
             <!--------------------------------------------------------------->

            <!------ Text 1 ------------------------------------------------->
            <tr>
                <td width="1%">&nbsp;</td>
                <td colspan="4" class="NormalJutify">
                    The following Terms of Service must be agreed to and abided by for use of the application and its services. 
                    Please be aware that <%=sSupplierName%> reserves the right to modify the Terms of Service at any time, 
                    and without notice as is deemed necessary by <%=sSupplierName%>. 
                    Please read these terms and conditions carefully.
                </td>
                <td width="1%">&nbsp;</td>
            </tr>
            <!--------------------------------------------------------------->

            <tr><td colspan="6" class="FourPX BorderBottom">&nbsp;</td></tr>

            <!--==================== Terms Of Service Agreement ======================================================-->
            
            <!------ Header ------------------------------------------------->
            <tr>
                <td width="1%">&nbsp;&nbsp;&nbsp;</td>
                <td nowrap align="left" colspan="2" class="Questions14Px">
                    Terms Of Service Agreement&nbsp;                    
                </td>
                <td align="right" colspan="2">Version 6 – Updated September 2018</td>
            </tr>
            <!--------------------------------------------------------------->

            <!------ Text 1 ------------------------------------------------->
            <tr>
                <td width="1%">&nbsp;</td>
                <td colspan="2" class="NormalJutify">
                    <%=sSupplierName%>'s primary objective is to value and support its customers wherever, whenever and however possible. 
                    <%=sSupplierName%>'s management and staff will provide the highest level of attention and dedication to all of its 
                    customers and subscribers. 
                </td>
                <td width="1%">&nbsp;</td>
                <td nowrap width="1%" rowspan="6" class="BorderLeft">
                    <table id="tblTOS" runat="server" cellpadding="2" cellspacing="0" border="0" style ="width: 100%;"></table>
                </td>
                <td width="1%">&nbsp;</td>
            </tr>
            <!--------------------------------------------------------------->

           <!------ Text 1 ------------------------------------------------->
            <tr>
                <td width="1%">&nbsp;</td>
                <td colspan="2" class="NormalJutify">
                    In pursuit of its primary objective, <%=sSupplierName%> (hereinafter referred to as <%=sSupplierCode%>) agrees to deliver 
                    the agreed upon services, as declared in the “Contact Agreement”, to its customers at the time of purchase, 
                    subject to the following Terms of Service (hereafter referred to as TOS).
                </td>
                <td width="1%">&nbsp;</td>
            </tr>
            <!--------------------------------------------------------------->

            <!------ Text 3 ------------------------------------------------->
            <tr>
                <td width="1%">&nbsp;</td>
                <td colspan="2" class="NormalJutify">
                    The term "subscriber" is applicable for SaaS mode, i.e., Software as a Service, in which, the application as well 
                    as data resides at a server maintained by <%=sSupplierName%>, whereas the 
                    subscriber (customers and its users) access the application via a web-browser and are billed 
                    based on a fixed periodic subscription fee.
                </td>
                <td width="1%">&nbsp;</td>
            </tr>
            <!--------------------------------------------------------------->

            <!------ Text 3 ------------------------------------------------->
            <tr>
                <td width="1%">&nbsp;</td>
                <td colspan="2" class="NormalJutify">
                    In addition, the use of <%=sSupplierCode%>'s service(s) by a customer / subscribers. constitutes an unconditional acceptance of 
                    and agreement to <%=sSupplierCode%>'s TOS. <%=sSupplierName%> reserves the right to change or modify the TOS at any time without prior notice.
                </td>
                <td width="1%">&nbsp;</td>
            </tr>
            <!--------------------------------------------------------------->

            <!------ Text 4 ------------------------------------------------->
            <tr>
                <td width="1%">&nbsp;</td>
                <td colspan="2" class="NormalJutify">
                    You, hereby, acknowledge that you have read this agreement, understood it and agree to by bound by its terms and conditions. 
                    You further agree that it is the complete and exclusive statement of the agreement between us relating to the subject matter of this agreement.
                </td>
                <td width="1%">&nbsp;</td>
            </tr>
            <!--------------------------------------------------------------->

            <!--==================== END - Terms Of Service Agreement ================================================-->

            <!------ GAP ---------------------------------------------------->
            <tr><td colspan="6" class="FourPX">&nbsp;</td></tr>
            <!--------------------------------------------------------------->
        </table><br /><br />
    </div>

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
