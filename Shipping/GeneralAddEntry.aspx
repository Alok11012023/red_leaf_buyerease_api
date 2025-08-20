<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GeneralAddEntry"
    CodeFile="GeneralAddEntry.aspx.vb" %>

<%@ Import Namespace="BuyerEaseBH" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCampaignEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    <link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <div runat="server">
        <script type="text/javascript" language="javascript">

         function pLoad()
		    {
                <%
				    If intSaveSuccess > 0 Then
				        Response.Write("parent.location = 'GeneralInvoiceEntry.aspx?OptionID=" & strOptionID & "&intmode=1&pRowID=" & strInvID & "';" & vbNewLine)
                       End If
                %>
             }

         //=== Save Details - For Validation Purpose ===================================================================
         function CallSaveButton()
		    {

		        if (document.getElementById("cboCompany").value == "0")
               {
                  alert("Please select Company !"); // prompt user
                  document.getElementById("cboCompany").focus(); //set focus back to control
                  return false;
              }

		        var l , strTemp = '', strTemp1 = '';
//                if(IsBlank(document.Form1.txtInvNo.value))
//                {
//	                alert('Please specify Invoice No !');
//	                document.Form1.txtInvNo.focus();
//	                return;
//                }
                if(IsBlank(document.Form1.txtInvDate.value) ) 
                {
	                alert('Invoice Date Can not be Blank !');
	                document.Form1.txtInvDate.focus();
	                return;
                }
            document.Form1.btnSubmit.click();
            return;          
		}
        
        //=== End - Save Details =============================================================
            
            function Close()
			{
				window.close();
}

        </script>
    </div>
    <form id='Form1' method='post' runat='server'>
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>

    <table cellpadding="1" cellspacing="0" width="100%" border="0">
        <!--==================================Top Header=============================================================-->
        <%  'Apply Header Footer 23June2015(By DK)
            FrontObject.GetPageHeader("GeneralAddEntry", False, False, 10, 1, "<a id='Top'>&nbsp;General Invoice Entry</a>", "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
        
        <!--==================================Top Header=============================================================-->
        <% If lblErrorMsg.Visible Then%>
        <tr>
            <td align="left" colspan="11" valign="top" class="BorderLeft BorderBottom">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
        </tr>
        <%End If%>
        <!--========== Header Start==========================================================================-->

         <%------- Invoice No, Temp Invoice No , Date --------------------------------------------------%>
        <tr>

           <%--<td nowrap width="2%" colspan="2" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;Temp Invoice No &nbsp;
            </td>
            <td width="20%" class="BorderRight BorderBottom questext2" title="Select Associate Type">
            <% 
                Response.Write("<input type='text' id='txttempInvNo' name='txttempInvNo' maxlength=50 class='InputNoBorder questext2 Bold' readonly style='width: 100%' TabIndex='1' />")
            %>
               
            </td>--%>

            <td nowrap width="2%" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                <% Response.Write("&nbsp; Invoice No<sup>*</sup>")%>
            </td>
            <td width="25%" valign="middle" colspan="3" class="BorderRight BorderBottom">
            <% 
                Response.Write("<input type='text' id='txtInvNo' name='txtInvNo' maxlength=50 class='InputNoBorder questext2 Bold' " & IIf(IsAutoInvoice, " ", "readonly") & " value='' style='width: 100%' TabIndex='3' />")
            %>
            </td>

            <td nowrap width="2%" colspan="2" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;Vendor Invoice No &nbsp;
            </td>
            <td width="20%" colspan="2" class="BorderRight BorderBottom questext2" title="Select Associate Type">
            <% 
                Response.Write("<input type='text' id='txtVendorInvoiceNo' name='txtVendorInvoiceNo' maxlength=20 class='InputNoBorder questext2 Bold' style='width: 100%' TabIndex='1' />")
            %>
            </td>

            <td nowrap width='2%' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;Dated<sup>*</sup></td>
            <td nowrap width='20%' colspan="2" class=' BorderTop BorderBottom BorderRight questext2'>
                <% Response.Write(FrontObject.GetC1DateTextHTML("txtInvDate", "hdInvDate", Trim(strInvDt), , , True, , , , FrontCommon.ShowMode.OnMouseOver))%>
            </td>
        </tr>
        <%------------------Company and Invoice Description---------------------------------------------------------%>

        <tr>

          <td nowrap width="2%" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">Invoice Description</td>
            <td width="40%" colspan="3" valign="middle" class="BorderRight BorderBottom">
              <% 
                  Response.Write("<input type='text' id='txtInvDes' name='txtInvDes' maxlength=50 class='InputNoBorder questext2 Bold' value='" & Replace(strInvNo, "'", "&#39;") & "' style='width: 100%' TabIndex='3' />")
            %>
            </td>
            <% 
                Response.Write("<td nowrap width='2%' Colspan='2' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp; Company * &nbsp;</td>")
            %>
             <td width="40%" colspan="2" class="BorderRight BorderBottom questext2"> <asp:dropdownlist id="cboCompany" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" ></asp:dropdownlist>
               <%
                   If Not cboCompany.Items.Count > 0 Then
                       Response.Write("&nbsp;" & cboCompany.SelectedItem.Text & "&nbsp;")
                   End If
					        %>
                            </td>
                            <td nowrap width="2%" colspan="5" valign="middle" class="BorderLeft BorderRight BorderBottom questext2"></td>
           
        </tr>
        <% 
            Response.Write("<tr id='trErrorMsg' style='display:none'>")
            Response.Write("<td id='tdErrorMsg' colspan='11' align='left' class='ErrorMessage Bold'></td>")
            Response.Write("</tr>")

            Response.Write("<tr><td colspan='11' align='center' class='FourPX'>&nbsp;")
            Response.Write("<input type='button' name='btnRaiseInvoice' id='btnRaiseInvoice' value='Save General Invoice' onclick='CallSaveButton()' class='InputButtonBorder XXSmall' style='WIDTH: 120px; HEIGHT: 20px; margin-top: 2px; margin-bottom: 2px;' />")
            Response.Write("&nbsp;</td></tr>")
            Response.Write("<tr >")
            Response.Write("<td colspan='11'><br><br><br><br><br><br><br><br></td>")
            Response.Write("</tr>")
            'Response.Write("<tr>")
            'Response.Write("<td nowrap colspan='11' valign='middle' class='BorderPageBottom silver XXSmall Italic'>")
            'Response.Write("All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font> ")
            'Response.Write("</td>")
            'Response.Write("</tr>")
            'Apply Header Footer 23June2015(By DK)
            FrontObject.GetPageFooter("GeneralAddEntry", False, False, 5, 6, "<div class='XXSmall Italic'></div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")

        %>

    </table>
    <div style="display: none">
        <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server"
            class="InputButtonBorder XXSmall" style="width: 60px; height: 20px" tabindex='72' />
    </div>
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    </form>
</body>
</html>
