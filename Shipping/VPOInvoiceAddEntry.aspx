<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VPOInvoiceAddEntry"
    CodeFile="VPOInvoiceAddEntry.aspx.vb" %>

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

    //=== PO Details =====================================================================
        function InvoicePOSelected()
            {
                var vpoType=GetValueByID('hdAssoTypeID');
                if (vpoType != 41)
                    LoadInvoicePODetails(0);
                else
                    LoadInvoiceChallanDetails(0);
            }
        
        function LoadInvoiceChallanDetails(jCalledFrom)
            {
                var arr, jPOString='', jPORef='';

                if(jCalledFrom > 0) 
                {
                    jPORef = document.Form1.txtPOListID.value;
                }
                else
                {
                    jPORef = document.Form1.hdPOListID.value;
                }
                
                jPOString = VPOInvoiceAddEntry.GetInvoiceChallanDetails(jPORef, jCalledFrom).value;
                if (jPOString == null || IsBlank(jPOString))
                    {
                        SetDisplayStyle(document.all.trPODtl, false);
                        SetDisplayStyle(document.Form1.btnRaiseInvoice, false);
                        document.Form1.hdPOListID.value = '';
                        document.Form1.txtPOListID.focus();
                        return;
                    }
                
                arr = jPOString.split('<%=Chr(252)%>');
                document.Form1.hdPOListID.value = arr[0];
//                if(arr.length > 1 && getInteger(arr[1]) > 0)
//                    document.all.tdErrorMsg.innerHTML = '&nbsp;' + (arr.length > 2 ? arr[2] : '') + '&nbsp;';

                document.all.tdLblBuyerPODt.innerHTML = '&nbsp;' + (arr.length > 1 ? arr[1] : '') + '&nbsp;';
                document.all.tdTxtBuyerPODt.innerHTML = '&nbsp;' + (arr.length > 2 ? arr[2] : '') + '&nbsp;';

                document.all.tdLblCustomer.innerHTML = '&nbsp;' + (arr.length > 3 ? arr[3] : '') + '&nbsp;';
                document.all.tdTxtCustomer.innerHTML = '&nbsp;' + (arr.length > 4 ? arr[4] : '') + '&nbsp;';
                document.all.tdLblVendor.innerHTML = '&nbsp;' + (arr.length > 5 ? arr[5] : '') + '&nbsp;';
                document.all.tdTxtVendor.innerHTML = '&nbsp;' + (arr.length > 6 ? arr[6] : '') + '&nbsp;';

                document.all.tdLblAssoName.innerHTML = '&nbsp;' + (arr.length > 7 ? arr[7] : '') + '&nbsp;';
                document.all.tdTxtAssoName.innerHTML = '&nbsp;' + (arr.length > 8 ? arr[8] : '') + '&nbsp;';
                
                SetDisplayStyle(document.all.trPODtl, true);
                SetDisplayStyle(document.all.trAssoDtl, true);
                SetDisplayStyle(document.Form1.btnRaiseInvoice,true);
                SetDisplayStyle(document.all.trErrorMsg, getInteger(arr[1]) > 0);
                return;
            }

        function LoadInvoicePODetails(jCalledFrom)
            {
                var arr, jPOString='', jPORef='', jAssoType='';

                if(jCalledFrom > 0) 
                {
                    jPORef = document.Form1.txtPOListID.value;
                    jAssoType = document.Form1.hdAssoTypeID.value;
                }
                else
                { 
                    jPORef = document.Form1.hdPOListID.value;
                    jAssoType = document.Form1.hdAssoTypeID.value;
                }
                
                jPOString = VPOInvoiceAddEntry.GetInvoicePODetails(jPORef, jAssoType, jCalledFrom).value;
                if (jPOString == null || IsBlank(jPOString))
                    {
                        SetDisplayStyle(document.all.trPODtl, false);
                        SetDisplayStyle(document.Form1.btnRaiseInvoice, false);
                        document.Form1.hdPOListID.value = '';
                        document.Form1.txtPOListID.focus();
                        return;
                    }
                
                arr = jPOString.split('<%=Chr(252)%>');
                document.Form1.hdPOListID.value = arr[0];
//                if(arr.length > 1 && getInteger(arr[1]) > 0)
//                    document.all.tdErrorMsg.innerHTML = '&nbsp;' + (arr.length > 2 ? arr[2] : '') + '&nbsp;';

                document.all.tdLblBuyerPODt.innerHTML = '&nbsp;' + (arr.length > 1 ? arr[1] : '') + '&nbsp;';
                document.all.tdTxtBuyerPODt.innerHTML = '&nbsp;' + (arr.length > 2 ? arr[2] : '') + '&nbsp;';

                document.all.tdLblCustomer.innerHTML = '&nbsp;' + (arr.length > 3 ? arr[3] : '') + '&nbsp;';
                document.all.tdTxtCustomer.innerHTML = '&nbsp;' + (arr.length > 4 ? arr[4] : '') + '&nbsp;';
                document.all.tdLblVendor.innerHTML = '&nbsp;' + (arr.length > 5 ? arr[5] : '') + '&nbsp;';
                document.all.tdTxtVendor.innerHTML = '&nbsp;' + (arr.length > 6 ? arr[6] : '') + '&nbsp;';

                document.all.tdLblAssoName.innerHTML = '&nbsp;' + (arr.length > 7 ? arr[7] : '') + '&nbsp;';
                document.all.tdTxtAssoName.innerHTML = '&nbsp;' + (arr.length > 8 ? arr[8] : '') + '&nbsp;';

                document.all.tdLblProcessName.innerHTML = '&nbsp;' + (arr.length > 9 ? arr[9] : '') + '&nbsp;';
                document.all.tdTxtProcessName.innerHTML = '&nbsp;' + (arr.length > 10 ? arr[10] : '') + '&nbsp;';
                document.Form1.hdPOPrcoess_RowID.value = (arr.length > 11 ? arr[11] : '');
                document.Form1.hdPOPrcoessID.value =(arr.length > 12 ? arr[12] : '');
                
                SetDisplayStyle(document.all.trPODtl, true);
                SetDisplayStyle(document.all.trAssoDtl, true);
                SetDisplayStyle(document.Form1.btnRaiseInvoice, true);
                //SetDisplayStyle(document.all.trErrorMsg, getInteger(arr[1]) > 0);
                return;
            }
    //=== End - PO Details ===============================================================
    
    //=== Open Masters / Help ============================================================
	    function OpenPOEntry()
	        {
	            if(!IsBlank(document.Form1.hdPOListID.value))
                    CallForm('BPO', document.Form1.hdPOListID.value);
	        }

        function OpenHelp(HelpID, TextID, TextDS, SearchOn)
	        {
	            window.open("../helps/HelpForm.aspx?HelpNo="+ HelpID +"&IdField="+TextID+"&TextField="+TextDS+"&TextAlso=T&SearchOn="+SearchOn+"","_blank","toolbars=no, scrollbars, status=yes, width=450, height=360");
	        }

	    function CallForm(jGenID, jRowID, jType, jIndex)
		    {
        		switch (jGenID) {
			        case 'ASSR' :     // Associate Right
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID="+((jRowID=='91') ? "90" : "10")+"&OptionID="+((jRowID=='91') ? "301087000" : "301052000")+"&AssociateTypeID="+jRowID+"&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
        				    break;
        		    case 'ASSE' :     // Associate Entry
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID="+((jRowID=='91') ? "90" : "10")+"&OptionID="+((jRowID=='91') ? "301087000" : "301052000")+"&AssociateTypeID="+jRowID+"&AssoType=04&AssoID="+jType+"&Mode=1&Param=1|"+(jIndex==null ? "" : jIndex)+"","_blank","toolbar=no, status=yes, scrollbars");           
        				    break;
        		    case 'TEAM' :     // LR
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;		
        		    case 'SUBT' :     // LR
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/SubTeamEntry.aspx?OptionId=<%=strOptionID%>&TeamType="+jRowID+"&pRowID="+jType+"&Mode=2&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;		
            		case 'BPO':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId="+jType+"&Mode=&pRowID="+jRowID+"&Param="); //,"_blank","toolbar=no, status=yes, scrollbars");
            				    break;	           	
            		case 'POI':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID="+jType2+"&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				    break;	           	
   			        default :
			                window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
		               }
			    return;
	        }
    //=== End Masters / Help =============================================================
	        
	    function pLoad()
		    {
                InitJS('VPOINVOICEADDENTRY', VPOInvoiceAddEntry, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
                
                <%
				    If intSaveSuccess > 0 Then
				        Response.Write("parent.location = 'VPOInvoiceEntry.aspx?OptionID=" & strOptionID & "&intmode=2&pRowID=" & strInvID & "&VPOID=" & Trim(Request("hdPOListID")) & "&AssoType=" & Trim(hdAssoTypeID.Value) & "';" & vbNewLine)
                        Response.Write("if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnSearchGo != null)" & vbNewLine)
                        Response.Write("window.opener.document.Form1.btnSearchGo.click();" & vbNewLine)
				        Response.Write("return;" & vbNewLine)
                    End If
                    
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(600, 440, true);" & vbNewLine)
	                End If
                %>
                
                if(document.Form1.txtPOListID != null) {
                    if(!IsBlank(document.Form1.hdPOListID.value)) LoadInvoicePODetails(0);
                    else if(!IsBlank(document.Form1.txtPOListID.value)) LoadInvoicePODetails(1);
                    document.Form1.txtPOListID.focus();
                }
			}

            // Calculate Balanced Amount
        function jsCalculateBalancedAmt() {
            var totalAmt, paidAmt, balancedAmt, balancedAmtID;
            totalAmt = GetValueByID('txtTotalAmt');
            paidAmt = GetValueByID('txtPaidAmt');
            balancedAmt = totalAmt - paidAmt;
            balancedAmtID = 'txtBalancedAmt'
            SetValueByID(balancedAmtID, '', balancedAmt);
        }

        // Open Help for PO Refrence
        function OpenPoRefHelp()
        {
            var vpoType=GetValueByID('hdAssoTypeID');
            if (vpoType == 0) {return false;}
            var sSearchOn = ""; 
            if (vpoType == 41)
            {
                jsOpenHelp("1024", "txtPOListID", "hdPOListID", "btn", sSearchOn);
            }
            else if (vpoType == 01)
            {
                //sSearchOn = " VPOTypeID= " + vpoType + "";  
                jsOpenHelp("1020", "txtPOListID", "hdPOListID", "btn", sSearchOn);
            }
            else if (vpoType == 11)
            {
                //sSearchOn = " VPOTypeID= " + vpoType + "";  
                jsOpenHelp("1027", "txtPOListID", "hdPOListID", "btn", sSearchOn);
            }
            else if (vpoType == 31 || vpoType == 36)
            {
          
                sSearchOn = " VPOTypeID= " + vpoType + "  And TrxType="+(vpoType==31 ?"14" : "31")+"";
                jsOpenHelp("1028", "txtPOListID", "hdPOListID", "btn", sSearchOn);
            }
//            if (AssoType == 01)
//            {
//                var sSearchOn = " VPOTypeID='01' ";   
//                jsOpenHelp("1020", "txtPOListID", "hdPOListID", "btn", sSearchOn);
//            }
//            if (AssoType == 11)
//            {
//                var sSearchOn = " VPOTypeID='11' ";   
//                jsOpenHelp("1020", "txtPOListID", "hdPOListID", "btn", sSearchOn);
//            }
//            if (AssoType == 31)
//            {
//                var sSearchOn = " VPOTypeID='31' ";   
//                jsOpenHelp("1020", "txtPOListID", "hdPOListID", "btn", sSearchOn);
//            }
        }

         //=== Save Details - For Validation Purpose ===================================================================
         function CallSaveButton()
		    {

               if(document.getElementById("cboAssoType").value == "0")
               {
                  alert("Please select Order Type !"); // prompt user
                  document.getElementById("cboAssoType").focus(); //set focus back to control
                  return false;
              }

              if (IsBlank(document.Form1.hdPOListID.value))
		        {
                     
                      alert("Please Select PO !");
		               return false;
		        }

		        var l , strTemp = '', strTemp1 = '';
                <% If Not blnInvNoAutoGenerate Then %>
                if(IsBlank(document.Form1.txtAssoInvNo.value))
                {
	                alert('Please specify Associate Invoice No !');
	                document.Form1.txtAssoInvNo.focus();
	                return;
                }
                <%End If %>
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
            FrontObject.GetPageHeader("VPOInvoiceAddEntry", False, False, 10, 1, "<a id='Top'>&nbsp;Invoice Entry</a>", "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
        
        <!--==================================Top Header=============================================================-->
        <!--==================================Button Header=============================================================-->
        <tr height='26'>
            <td align="right" colspan='11' valign="top" class="BorderLeft BorderBottom">
                &nbsp;
                <%--<asp:Button ID="btnSaveDetails" runat="server" Text="Save" OnClientClick="return CallSaveButton();"
                    class="InputButtonBorder XXSmall" Style="width: 60px; height: 20px;" />--%>
            </td>
        </tr>
        <!--==================================Button Header=============================================================-->
        <% If lblErrorMsg.Visible Then%>
        <tr>
            <td align="left" colspan="10" valign="top" class="BorderLeft BorderBottom">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
        </tr>
        <%End If%>
        <!--========== Header Start==========================================================================-->
        <!--==== Associate Type, PO List ====-->
        <tr>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;Order Type * &nbsp;
            </td>
            <td width="35%" class="BorderRight BorderBottom questext2" title="Select Associate Type">
                <asp:DropDownList ID="cboAssoType" AutoPostBack="true" runat="server" Height="22"
                    Width="100%" Font-Size="X-Small" TabIndex="11">
                </asp:DropDownList>
                <input id='hdAssoTypeID' type='hidden' name='hdAssoTypeID' value='' runat="server" />
            </td>
            <% 
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Select PO * &nbsp;</td>")
                Response.Write("<input type='button' name='btn' id='btn' onclick='javascript:InvoicePOSelected()' value='' style='width:0px; display:none; width:0px'  />")
                Response.Write("<td width='39%' class='BorderRight BorderBottom'><input id='txtPOListID' name='txtPOListID' type='text' value='' readonly class='InputNoBorder' style='width:90%' />")
                
                Response.Write("<IMG style='CURSOR: pointer' onclick='javascript:OpenPoRefHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' style='width:5%' name='imgHelp'></td>")
                Response.Write("<input type='hidden' value='' name='hdPOListID' id='hdPOListID' >")
                Response.Write("<input type='hidden' value='' name='hdPOPrcoessID' id='hdPOPrcoessID' >")
                Response.Write("<input type='hidden' value='' name='hdPOPrcoess_RowID' id='hdPOPrcoess_RowID' >")
            %>
            <td nowrap colspan='3'>&nbsp;&nbsp;</td>
            <td>&nbsp;&nbsp;</td>
        </tr>

        <%------- Company, Order Date & Order No -------------------------------------%>
            <tr id='trPODtl' style='display:none' height='20'>
                <td id='tdLblCustomer' nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;</td>
                <td id='tdTxtCustomer' nowrap width="35%" class="BorderRight BorderBottom questext2">&nbsp;</td>
                <td id='tdLblVendor' nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;</td>
                <td id='tdTxtVendor' nowrap width='44%' class='BorderRight BorderBottom'>&nbsp;</td>
                <td id='tdLblBuyerPODt' nowrap width='1%' valign='middle' class='BorderTop BorderRight questext2'>&nbsp;</td>
                <td id='tdTxtBuyerPODt' nowrap width='100%' colspan="6" class=' BorderTop BorderBottom questext2'>&nbsp;</td>
            </tr>
        <%---------------------------------------------------------------------------%>

        <%------- Associate Name -------------------------------------%>
            <tr id='trAssoDtl' style='display:none' height='20'>
                <td id='tdLblAssoName' nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;</td>
                <td id='tdTxtAssoName' nowrap width="35%" class="BorderRight BorderBottom questext2">&nbsp;</td>
                <td id='tdLblProcessName' nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;</td>
                <td id='tdTxtProcessName' nowrap width='44%' class='BorderRight BorderBottom'>&nbsp;</td>
                <td id='td5' nowrap width='1%' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;</td>
                <td id='td6' nowrap width='100%' colspan="6" class=' questext2'>&nbsp;</td>
            </tr>
        <%---------------------------------------------------------------------------%>

        <%------- Invoice No, Date --------------------------------------------------%>
        <tr>
            <td nowrap width="1%" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">
                <% Response.Write("&nbsp; Asso. Invoice No" & IIf(CommonFxn.CodeGenerationLogic.IsFeedable("71"), "<sup>*</sup>", ""))%>
            </td>
            <td width="39%" colspan="4" valign="middle" class="BorderRight BorderBottom">
            <%  If blnInvNoAutoGenerate = False Then
                    Response.Write("<input type='text' id='txtAssoInvNo' name='txtAssoInvNo' maxlength=50 class='InputNoBorder questext2 Bold' value='" & Replace(strAssoInvNo, "'", "&#39;") & "' style='width: 100%' TabIndex='3' />")
                Else
                     Response.Write("<input type='text' id='txtAssoInvNo' name='txtAssoInvNo' maxlength=50 class='InputNoBorder questext2 Bold' readonly value='" & Replace(strAssoInvNo, "'", "&#39;") & "' style='width: 100%' TabIndex='3' />")
                End If
               
            %>
            </td>
            <td nowrap width='1%' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;Dated<sup>*</sup></td>
            <td nowrap width='100%' colspan="6" class=' BorderTop BorderBottom questext2'>
                <% Response.Write(FrontObject.GetC1DateTextHTML("txtInvDate", "hdInvDate", Trim(strInvDt), , , True, , , , FrontCommon.ShowMode.OnMouseOver))%>
            </td>
        </tr>
        <%---------------------------------------------------------------------------%>

        <% 
            Response.Write("<tr id='trErrorMsg' style='display:none'>")
            Response.Write("<td id='tdErrorMsg' colspan='11' align='left' class='ErrorMessage Bold'></td>")
            Response.Write("</tr>")

            Response.Write("<tr><td colspan='11' align='center' class='FourPX'>&nbsp;")
            Response.Write("<input type='button' name='btnRaiseInvoice' id='btnRaiseInvoice' value='Raise Invoice' onclick='CallSaveButton()' class='InputButtonBorder XXSmall' style='WIDTH: 120px; HEIGHT: 20px; margin-top: 2px; margin-bottom: 2px; display:none; ' />")
            Response.Write("&nbsp;</td></tr>")

            'Response.Write("<tr>")
            'Response.Write("<td nowrap colspan='11' valign='middle' class='BorderPageBottom silver XXSmall Italic'>")
            'Response.Write("All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font> ")
            'Response.Write("</td>")
            'Response.Write("</tr>")
            'Apply Header Footer 23June2015(By DK)
            FrontObject.GetPageFooter("VPOInvoiceAddEntry", False, False, 10, 1, "<div class='XXSmall Italic'></div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")
               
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
