<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GeneralInvoiceEntry"
    CodeFile="GeneralInvoiceEntry.aspx.vb" %>
<%@ Import Namespace="BuyerEaseBH" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body style="margin: 0 0 0 0" onload='pLoad()'>
<script type="text/javascript" language="javascript">
    //=== Save Details - For Validation Purpose ===================================================================

     function SelectAllItem()
            {
                var i;

                if(document.Form1.chkRemove == null) return;

                if(document.Form1.chkRemove.length == null) {
                  if(!document.Form1.chkRemove.disabled) {
                      document.Form1.chkRemove.checked = document.Form1.chkRemoveAll.checked;
                      SelectInvoice(0);
                                    }
                    }
                    else {
                        for(i=0;i<document.Form1.chkRemove.length;i++) {
                        
                                if(!document.Form1.chkRemove[i].disabled) {
                                        document.Form1.chkRemove[i].checked = document.Form1.chkRemoveAll.checked;
                                        SelectInvoice(i);
                                    }
                            }
                    }
            }
        function SelectInvoice(jIdx)
            {
                var IsSelected=false;
                if(document.Form1.chkRemove == null) return;
                
                if(document.Form1.chkRemove.length == null)
                        {
                            IsSelected = document.Form1.chkRemove.checked;
                            if(document.all.imgClaimSettleAdd != null)
                            if(IsSelected)
                                {
                                   //document.Form1.txtDtlDNAmount.value = document.Form1.txtDtlCalcDNAmount.value;
                                }
                        
                        }
                    else
                        {
                            IsSelected = document.Form1.chkRemove[jIdx].checked;
                           if(IsSelected)
                                {
                                
                                   //ocument.Form1.txtReceivedTD[jIdx].value = document.Form1.txtDtlDNAmount[jIdx].value;
                                }
                        }
            }
          
    function callSubmit() {

    if(ItemDescription_Save() == false) {
        alert('please check your item Details');
        return false;
        }

        if (! Section_Save('TaxesCalculation', 1) ) {
           return false;
        }

        if (document.getElementById("cboCompany").value == "0") {
            alert("Please select Company !"); // prompt user
            document.getElementById("cboCompany").focus(); //set focus back to control
            return false;
        }

        var l, strTemp = '', strTemp1 = '';
        if (IsBlank(document.Form1.txtInvNo.value)) {
            alert('Please specify Invoice No !');
            document.Form1.txtInvNo.focus();
            return;
        }
        if (IsBlank(document.Form1.txtInvDate.value)) {
            alert('Invoice Date Can not be Blank !');
            document.Form1.txtInvDate.focus();
            return;
        }
        document.Form1.btnSubmit.click();
        return;
    }

    //=== End - Save Details =============================================================

    function Close() {
        window.close();
    }


    function pLoad()
			{
           
                if(<%=intCloseMe%>==1)	window.close();

				if(<%=Iif(blnRefresh,1,0)%>==1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnRefresh != null) 
				    window.opener.document.Form1.btnRefresh.click();

                    	
			}

            //PRINTING
            	function PrintDocs(jrptType,jRowID,jModule,jMode)
    	    {
    	    if(jMode > 0)
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&module="+jModule+"&rptType="+jrptType+"");
		    else
    	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jrptType+"");
    	    }
    	

</script>
    <div runat="server">
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table cellpadding="1" cellspacing="0" width="100%" border="0">
        <% If lblErrorMsg.Visible Then%>
        <tr>
            <td align="left" colspan="11" valign="top" class="BorderLeft BorderBottom">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
        </tr>
        <%End If%>
        <!--==================================Top Header=============================================================-->
         <%  'Apply Header Footer 23June2015(By DK)
             FrontObject.GetPageHeader("GeneralInvoiceEntry", False, False, 10, 1, "<a id='Top'>&nbsp;Invoice Details</a>", "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
        
        <!--==================================Top Header=============================================================-->
        <!--==================================Button Header=============================================================-->
        <tr height='26'>
           
              <td align="left" colspan="5" valign="top" class="BorderLeft BorderBottom">&nbsp;
						<input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='192'/>
						<input type="submit" id="btnHold" name="btnHold" value="Hold..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
						<input type="submit" id="btnClose" name="btnClose" value="Close..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
                        <input type="submit" id="btnCancel" name="btnCancel" value="Cancel..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
						<input type="submit" id="btnDelete" name="btnDelete" value="Delete..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
						<input type="button" id="btnRework" name="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
                        <input type="submit" id="btnApprove" name="btnApprove" value="Approve..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
					</td>
					<td nowrap colspan='6' align='right' class="BorderBottom BorderRight">
                        <cc1:C1Menu ID="mnuPOOptions" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                            ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
					</td>

               <%-- <asp:Button ID="btnSaveDetails" runat="server" OnClientClick="return CallSaveButton();"
                    class="InputButtonBorder XXSmall" Style="width: 60px; height: 20px;" />--%>
           
        </tr>
        <!--==================================Button Header=============================================================-->
        <!--==========Header Start==========================================================================-->
        
         <%------- Invoice No, Temp Invoice No , Date --------------------------------------------------%>
        <tr>
            
            <td nowrap width="2%" colspan="2" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;Temp Invoice No &nbsp;
            </td>
            <td width="20%" class="BorderRight BorderBottom questext2">
            <% 
                Response.Write("<input type='text' id='txttempInvNo' name='txttempInvNo' readonly value='" & Replace(strtempinv, "'", "&#39;") & "' maxlength=50 class='InputNoBorder questext2 Bold' style='width: 100%' TabIndex='1' />")
            %>
            </td>

            <td nowrap width="2%" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                <% Response.Write("&nbsp; Invoice No<sup>*</sup>")%>
            </td>
            <td width="20%" valign="middle" class="BorderRight BorderBottom">
            <% 
                Response.Write("<input type='text' id='txtInvNo' name='txtInvNo' maxlength=50 class='InputNoBorder questext2 Bold' " & IIf(IsAutoInvoice, " ", "readonly") & " value='" & Replace(strInvNo, "'", "&#39;") & "' style='width: 100%' TabIndex='3' />")
            %>
            </td>
          
          
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;Vendor Invoice No &nbsp;
            </td>
            <td width="20%" class="BorderRight BorderBottom questext2" title="Select Associate Type">
            <% 
                Response.Write("<input type='text' id='txtVendorInvoiceNo' name='txtVendorInvoiceNo' value='" & Replace(strVendorInv, "'", "&#39;") & "' maxlength=20 class='InputNoBorder questext2 Bold' style='width: 100%' TabIndex='3' />")
            %>
            </td>

            <td nowrap width='2%' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;&nbsp;&nbsp; Date* &nbsp;&nbsp;&nbsp;</td>
            <td nowrap width='20%' colspan="4" class=' BorderTop BorderBottom BorderRight questext2'>
                <% Response.Write(FrontObject.GetC1DateTextHTML("txtInvDate", "hdInvDate", strinvDate,intDtFormat, , True, , , , FrontCommon.ShowMode.OnMouseOver))%>
            </td>
        </tr>
        <%------------------Company and Invoice Description---------------------------------------------------------%>
        <tr>
          <td nowrap width="2%" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">Invoice Description</td>
            <td width="40%" colspan="4" valign="middle" class="BorderRight BorderBottom">
              <% 
                  Response.Write("<input type='text' id='txtInvDes' name='txtInvDes' maxlength=50 class='InputNoBorder questext2 Bold' " & IIf(CommonFxn.CodeGenerationLogic.IsFeedable("71"), " ", "readonly") & " value='" & Replace(strInvDes, "'", "&#39;") & "' style='width: 100%' TabIndex='3' />")
            %>
            </td>
            <% 
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp; Company * &nbsp;</td>")
            %>
             <td width="40%" colspan="1" class="BorderRight BorderBottom questext2"> 
             <asp:dropdownlist id="cboCompany" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="False" Enabled="false" ></asp:dropdownlist>
               <%
                   'If Not cboCompany.Items.Count > 0 Then
                   '    Response.Write("&nbsp;" & cboCompany.SelectedItem.Text & "&nbsp;")
                   'End If
					        %>
                  </td>
                   <td nowrap width='2%' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;Payment Due Date &nbsp;</td>
            <td nowrap width='20%' colspan="3"  class=' BorderTop BorderBottom BorderRight questext2'>
                <% Response.Write(FrontObject.GetC1DateTextHTML("txtPayDueDate", "hdPayDueDate", strPayDueDate, intDtFormat, , , , , , FrontCommon.ShowMode.OnMouseOver))%>
            </td>
        </tr>
        <!--==========Header End==========================================================================-->
    </table>
    <br />
    <br />

     
       <% 
           '' --------------- Item Detail Header ----------------------------------------------------->
         Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
           Response.Write("<tr class='silver' height='22'>")
           Response.Write("<td nowrap align='left' colspan='7'>&nbsp;<a id='A1' class='questext Bold SmallCaps' href='#Top'>Item Details</a></td>")
           Response.Write("<td align='right' valign='middle'><input type='button' id='btnAdd' name='btnAdd' value='Add' onclick='ItemDescription_AddRows()' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px'/> &nbsp; &nbsp;")%>
           <input type='submit' name='btnSetDelete' id='btnSetDelete' value='Remove...' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' runat='server'/>
            <% Response.Write("</td>")
         Response.Write("</tr>")
         Response.Write("</table>")
           Response.Write("<table id='ItemDescription_Table' name='ItemDescription_Table' border='0' style='width:100%'></table>")
         %>


           <%
        'Taxes Calculation
        DisplayHTMLTaxesCal(strTaxesCalculation)
        'Taxes Calculation
    %>

        <% 
            ' --------------- Remarks ----------------------------------------------------->
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
        Response.Write("<tr class='silver' height='22'>")
        Response.Write("<td nowrap align='left' colspan='7'>&nbsp;<a id='A1' class='questions Bold SmallCaps' href='#Top'>Remarks</a></td>")
        Response.Write("<td align='right' valign='middle'>&nbsp;&nbsp;<a href='#Top' class='AncHomePage XXSmall'>Top</a>&nbsp;</td>")
        Response.Write("</tr>")

        Response.Write("<tr>")
            Response.Write("<td colspan='8' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
            Response.Write("<textarea id='txtRemarks'  " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Enter Remark") & "  name='txtRemarks' TabIndex='76' rows='5' class='inputNoBorder questext' style='width:100%' onblur='javascript:CheckTextAreaLength(this,1000)' >" & Replace(strRemark, "'", "&#39;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='8' class='NinePx'>&nbsp;</td></tr>")
            Response.Write("</table>")
            
            ''For Hidden field 
            
            Response.Write("<input type='hidden' name='hdSaveItemDtl' id='hdSaveItemDtl'/>")
        %>
        <br />
        <br />
        <%
            'Apply Header Footer 23June2015(By DK)
            FrontObject.GetPageFooter("GeneralInvoiceEntry", False, True, 1, 1, "<div class='XXSmall Italic'></div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")
            %>
    <input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 0px;
        height: 0px; visibility: hidden" type="Submit" />
    <!-- ----------------------------------------------------------------------- -->
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True"
        OnEscPressedClose="True">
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
