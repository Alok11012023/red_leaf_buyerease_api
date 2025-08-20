<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InvoiceAddEntry" CodeFile="InvoiceAddEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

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
    function OpenInvoicePOHelp()
        {
            window.open("InvoicePOHelp.aspx?OptionID=<%=strOptionID%>&HdrID=");
        }
        function InvoicePOSelected()
            {
               if (IsBlank(document.Form1.txtFedPONo2.value)) return;
          
               document.Form1.txtFedPONo.value = document.Form1.txtFedPONo2.value;
               document.Form1.txtFedPONo2.value = '';
               LoadInvoicePODetails(0);
            }

        function LoadInvoicePODetails(jCalledFrom)
            {
                var arr, jPOString='', jPORef='', jjVal1='', jVal2='';

                document.Form1.txtFedPONo2.value = '';
                if(jCalledFrom > 0) jPORef = document.Form1.txtFedPONo.value;
                    else jPORef = document.Form1.hdPOID.value;

                jPOString = InvoiceAddEntry.GetInvoicePODetails(jPORef, jCalledFrom).value;
                if (jPOString == null || IsBlank(jPOString))
                    {
                        SetDisplayStyle(document.all.trPODtl, false);
                        SetDisplayStyle(document.Form1.btnRaiseInvoice, false);
                        document.Form1.hdPOID.value = '';
                        document.Form1.hdPOType.value = '';

                        document.all.tdLblPOTypeDs.innerHTML = '&nbsp;Incorrect PO No.';

                        // alert('The specified PO No. does not exist.\n\nPlease select the PO No.');
                        document.Form1.txtFedPONo.focus();
                        return;
                    }
                
                arr = jPOString.split('<%=Chr(252)%>');
                document.Form1.hdPOID.value = arr[0];
                if(arr.length > 1 && getInteger(arr[1]) > 0)
                    document.all.tdErrorMsg.innerHTML = '&nbsp;' + (arr.length > 2 ? arr[2] : '') + '&nbsp;';

                document.Form1.hdPOType.value = arr[3];
                document.all.tdLblPOTypeDs.innerHTML = '&nbsp;' + (arr.length > 4 ? arr[4] : '') + '&nbsp;';

                document.all.tdLblIIPONo.innerHTML = '&nbsp;' + (arr.length > 5 ? arr[5] : '') + '&nbsp;';
                document.all.tdTxtIIPONo.innerHTML = '&nbsp;' + (arr.length > 6 ? arr[6] : '') + '&nbsp;';
                document.all.tdLblReciptDate.innerHTML = '&nbsp;' + (arr.length > 7 ? arr[7] : '') + '&nbsp;';
                document.all.tdTxtReciptDate.innerHTML = '&nbsp;' + (arr.length > 8 ? arr[8] : '') + '&nbsp;';

                document.all.tdLblBuyerPONo.innerHTML = '&nbsp;' + (arr.length > 9 ? arr[9] : '') + '&nbsp;';
                document.all.tdTxtBuyerPONo.innerHTML = '&nbsp;' + (arr.length > 10 ? arr[10] : '') + '&nbsp;';
                document.all.tdLblBuyerPODt.innerHTML = '&nbsp;' + (arr.length > 11 ? arr[11] : '') + '&nbsp;';
                document.all.tdTxtBuyerPODt.innerHTML = '&nbsp;' + (arr.length > 12 ? arr[12] : '') + '&nbsp;';

                document.all.tdLblCustomer.innerHTML = '&nbsp;' + (arr.length > 13 ? arr[13] : '') + '&nbsp;';
                document.all.tdTxtCustomer.innerHTML = '&nbsp;' + (arr.length > 14 ? arr[14] : '') + '&nbsp;';
                document.all.tdLblVendor.innerHTML = '&nbsp;' + (arr.length > 15 ? arr[15] : '') + '&nbsp;';
                document.all.tdTxtVendor.innerHTML = '&nbsp;' + (arr.length > 16 ? arr[16] : '') + '&nbsp;';

                document.all.tdLblTeam.innerHTML = '&nbsp;' + (arr.length > 17 ? arr[17] : '') + '&nbsp;';
                document.all.tdTxtTeam.innerHTML = '&nbsp;' + (arr.length > 18 ? arr[18] : '') + '&nbsp;';
                document.all.tdLblMR.innerHTML = '&nbsp;' + (arr.length > 19 ? arr[19] : '') + '&nbsp;';
                document.all.tdTxtMR.innerHTML = '&nbsp;' + (arr.length > 20 ? arr[20] : '') + '&nbsp;';
                document.all.tdLblLR.innerHTML = '&nbsp;' + (arr.length > 21 ? arr[21] : '') + '&nbsp;';
                document.all.tdTxtLR.innerHTML = '&nbsp;' + (arr.length > 22 ? arr[22] : '') + '&nbsp;';

                if(jCalledFrom == 0 || IsBlank(document.Form1.txtFedPONo.value) ) {
                    document.Form1.txtFedPONo.value = (arr.length > 23 ? arr[23] : '');
                    }

                if(arr.length > 24 && !IsBlank(arr[24])) {
                        document.all.tdLblShipTo.innerHTML = '&nbsp;Ship To&nbsp;';
                        document.all.tdTxtShipTo.innerHTML = arr[24];
                    }
                    else {
                        document.all.tdLblShipTo.innerHTML = '&nbsp;';
                        document.all.tdTxtShipTo.innerHTML = '&nbsp;';
                    }

                SetDisplayStyle(document.all.trPODtl, true);
                SetDisplayStyle(document.Form1.btnRaiseInvoice, getInteger(arr[1]) == 0);
                SetDisplayStyle(document.all.trErrorMsg, getInteger(arr[1]) > 0);
                return;
            }
    //=== End - PO Details ===============================================================
    
    //=== Save Details ===================================================================
   function RaiseInvoiceNow()
	 {
	    var l , strTemp = '', strTemp1 = '';
        if(IsBlank(document.Form1.txtInvNo.value) && <%=Iif(CommonFxn.CodeGenerationLogic.IsFeedable("71"),1,0)%> == 1)
                {
	                alert('Please specify <%=strInvoiceNoCaption%>!');
	                document.Form1.txtInvNo.focus();
	                return;
                }
        if(IsBlank(document.Form1.txtInvDate.value) ) 
                {
	                alert('Invoice Date Can not be Blank!');
	                document.Form1.txtInvDate.focus();
	                return;
                }
        if(document.Form1.choShipTo != null) document.Form1.choShipTo.disabled = false;
        document.Form1.btnSubmit.click();
        return;          
    }
    //=== End - Save Details =============================================================
    
    //=== Open Masters / Help ============================================================
	    function OpenPOEntry()
	        {
	            if(!IsBlank(document.Form1.hdPOID.value))
                    CallForm('BPO', document.Form1.hdPOID.value);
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
       function CallEntryForm(jSearchID)
			{
				switch (jSearchID) {
            		case 'INVENT' :     // Invoice Entry
                    var AssInvId=GetValueByID('hdAssoInv');
                    var str= "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID=&Mode=1&AssoInvID="+AssInvId+"&Param=";
            				
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID=&Mode=1&Param=&AssoInvID="+AssInvId+"");  //,"_blank","toolbar=no, status=yes, scrollbars");
            				break;				
            		default:
                	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID=&Mode=2&Param=&AssoInvID="+AssInvId+"","_blank","toolbar=no, status=yes, scrollbars");
			           }
				return;
    	    }

    //=== End Masters / Help =============================================================
   
        function Close()
	        {
		        window.close();
	        }
	        
	    function pLoad()
		    {
                InitJS('INVOICEADDENTRY', InvoiceAddEntry, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
                
                <%
				    If intSaveSuccess > 0 Then
				        Response.Write("parent.location = 'InvoiceEntry.aspx?OptionID=" & strOptionID & "&intmode=2&pRowID=" & strInvID & "';" & vbNewLine)
                        Response.Write("if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnSearchGo != null)" & vbNewLine)
                            Response.Write("window.opener.document.Form1.btnSearchGo.click();" & vbNewLine)
				        Response.Write("return;" & vbNewLine)
				    End If

	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(600, 440, true);" & vbNewLine)
	                End If
                %>
                
                if(document.Form1.txtFedPONo != null) {
                    if(!IsBlank(document.Form1.hdPOID.value)) LoadInvoicePODetails(0);
                    else if(!IsBlank(document.Form1.txtFedPONo.value)) LoadInvoicePODetails(1);
                    document.Form1.txtFedPONo.focus();
                }
			}
        </script>
    </div>
		<form id='Form1' method='post' runat='server'>
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
	        <%
	            DisplayData()
            %>
		    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
		    <div style="display: none">
            <input type="hidden" name="hdAssoInv" id="hdAssoInv" />
            <input type="text" name="txtAssoInv" id="txtAssoInv" />
             <input type="button" id="btnAssoInv" name="btnAssoInv" onclick="CallEntryForm('INVENT')" style="width:0px;height:0px;visibility:hidden" />
                <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72'/>
            </div>
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
        </form>
	</body>
</html>
