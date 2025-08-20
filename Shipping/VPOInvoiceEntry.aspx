<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VPOInvoiceEntry" CodeFile="VPOInvoiceEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pLoad()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">

    // Check InvoiceQty is not greater that AcceptedQty
    function jsCheckInvQty()
    {
     var Tbl_InvDTL = GetObjectByID('Tbl_Inv');
    var Tbl_InvDTL_Index=Tbl_InvDTL.rows.length;
   if(Tbl_InvDTL_Index>1){
     for(var i=0;i<(Tbl_InvDTL_Index-1);i++){
     if(! jsCheck(i)){ return false;}
      }
     }
    
     return true;
    }
    function jsCheck(iRow)
    {
        var InvoiceQty=0, AcceptedQty=0,InvoicePrice=0,ItemPOPrice=0,MsgQty="",MsgRate="";
        InvoiceQty = getNumeric(GetValueByID('txtInvoiceQty_' + iRow));
        AcceptedQty = getNumeric(GetValueByID('txtAcceptedQty_' + iRow));
        SetAttributeByID('txtInvoicePrice_' + iRow,'','color','');
        SetAttributeByID('txtInvoiceQty_' + iRow,'','color','');
         InvoicePrice = getNumeric(GetValueByID('txtInvoicePrice_' + iRow));
         ItemPOPrice = getNumeric(GetValueByID('txtPOPrice_' + iRow));
        var ChkRemove = GetValueByID('chkRemove_' + iRow, 'chk');        
//        if (InvoiceQty > AcceptedQty && ChkRemove == false) // Comment by Vivek cause toram : not want to validate .
//        {
//           SetAttributeByID('txtInvoiceQty_' + iRow,'','color','red');
//            alert('Invoice Qty Can not be greater than Accepted Qty!');
//	        return false;
//        }
        if (InvoicePrice > ItemPOPrice && ChkRemove == false)
        {
            SetAttributeByID('txtInvoicePrice_' + iRow,'','color','red');
            alert('Invoice Item Price can not be greater than PO Item Price!');
	        return false;
        }
     
        return true;
    }

    function OpenDtlHelp()
	        {
	            var jVendorID='', jCompanyID='', jVPOTypeID=''; 
                     jVendorID = document.Form1.txtVendorID.value
                     jCompanyID = document.Form1.txtCompanyID.value
                     jVPOTypeID = document.Form1.txtVPOType.value;
	            window.open("InvoiceVPOHelp.aspx?OptionID=<%=strOptionID%>&InvoiceID=<%=Trim(strpRowID)%>&VendorID="+jVendorID+"&CompanyID="+jCompanyID+"&VPOTypeID="+jVPOTypeID+"");
	        }

    function OpenAssEntry(jAType, jSection)
	    {
	        var jAssoType = '', jAssoID = ''; 
	        switch (jAType) {
	            case 2:        // Company
	                    jAssoType = '91';
	                    jAssoID = document.Form1.txtCompanyID.value; 
	                    break;
	            case 1:        // Vendor
	                    jAssoType = '02';
	                    jAssoID = document.Form1.txtVendorID.value; 
	                    break;
	            default:       // Customer
	                    jAssoType = '01';
	                    jAssoID = document.Form1.txtCustomerID.value; 
	                    break;
                }
            if(!IsBlank(jAssoID)) CallForm('ASSE', jAssoType, jAssoID, jSection);
                
        }

        function getParameterByName(name) 
        {
            name = name.replace(/[\[]/, "\\[").replace(/[\]]/, "\\]");
            var regex = new RegExp("[\\?&]" + name + "=([^&#]*)"),
            results = regex.exec(location.search);
            return results === null ? "" : decodeURIComponent(results[1].replace(/\+/g, " "));
        }

        // Open Help for PO Refrence
        function OpenPoRefHelp()
        {
            var AssoType= getParameterByName('AssoType');
            var VPOID = getParameterByName('VPOID');
            if (AssoType == 0) {return false;}
            if (AssoType == 16)
            {
                var sSearchOn = " VH.VPOTypeID='01' And VH.pRowID <> '" + VPOID + "' ";   
                jsOpenHelp("1020", "txtPOListID", "hdPOListID", "btn", sSearchOn);
            }
            if (AssoType == 17)
            {
                var sSearchOn = " VH.VPOTypeID='11' And VH.pRowID <> '" + VPOID + "' ";   
                jsOpenHelp("1020", "txtPOListID", "hdPOListID", "btn", sSearchOn);
            }
            if (AssoType == 18)
            {
                var sSearchOn = " VH.VPOTypeID='31' And VH.pRowID <> '" + VPOID + "' ";   
                jsOpenHelp("1020", "txtPOListID", "hdPOListID", "btn", sSearchOn);
            }
        }

	//========================= Modify Item Description ========================================

    function ChangeInvItemDescr(jIdx)
        {
            var jInvItemDescr='';
            if(document.Form1.hdpRowID == null) return;
            if(document.Form1.hdpRowID.length == null) {
                    jInvItemDescr = document.Form1.hdInvItemDescr.value;
                    if(IsBlank(jInvItemDescr))
                        jInvItemDescr = document.Form1.hdPOItemDescr.value;
                }
                else {
                        jInvItemDescr = document.Form1.hdInvItemDescr[jIdx].value;
                        if(IsBlank(jInvItemDescr))
                            jInvItemDescr = document.Form1.hdPOItemDescr[jIdx].value;
                    }
            jInvItemDescr = window.prompt("Modify Item Description", jInvItemDescr);  
            if(jInvItemDescr != null) {
            if(document.Form1.hdpRowID.length == null)
                    document.Form1.hdInvItemDescr.value=jInvItemDescr;
                else
                    document.Form1.hdInvItemDescr[jIdx].value=jInvItemDescr;
                }
        }

    //=== Save Details ===================================================================
   function callSubmit(sButton,iAction)
	 {
	    var l, strTemp = '', strTemp1 = '';
        if(IsBlank(document.Form1.txtInvNo.value)) {
	        alert('Please specify Invoice No !');
	        document.Form1.txtInvNo.focus();
	        return;
        }
        if(IsBlank(document.Form1.txtInvDate.value) )  {
	        alert('Invoice Date Can not be Blank!');
	        document.Form1.txtInvDate.focus();
	        return;
        }

        <%if Trim(dtHdr.Rows(0).Item("pRowID")) <> "" and dtItemDtl.rows.count > 0 then %>	
            if(!SaveItemDetails()) return;
	    <%End if%>

        if (! Section_Save('TaxesCalculation', 1) ) {
           return false;
        }

        SetAttributeByID(sButton, 'btn', 'click', '');

        return;
      }

      function SaveItemDetails()
        {
        var str="", jFldSep = '|';
         var iMaxRow = GetValueByID('hdmaxRow');

         for(var iRow=0;iRow<iMaxRow;iRow++){
           var RowID=GetValueByID('hdpRowID_'+iRow);
            var InvoiceQty=getNumeric(GetValueByID('txtInvoiceQty_'+iRow));
            var InvoicePrice=getNumeric(GetValueByID('txtInvoicePrice_'+iRow));
            var TotalAmt=getNumeric(GetValueByID('txtTotalAmt_'+iRow));
            var ChkRemove=GetValueByID('chkRemove_'+iRow,'chk');
            str += ((str=='') ? "" : "~") + RowID;
            str += jFldSep + InvoiceQty;
            str += jFldSep + InvoicePrice;
            str += jFldSep + TotalAmt;
            str += jFldSep + ((ChkRemove) ? 1 : 0)
         }
            SetValueByID('hdDtlValues','',str);
            return true;          
        }

    //=== End - Save Details =============================================================
    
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
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Inventory/VendorPO/VPOEntry.aspx?OptionId=302041000&Mode=&pRowID="+jRowID+"&Param="); //,"_blank","toolbar=no, status=yes, scrollbars");
            				    break;	           	
            		case 'POI':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Inventory/VendorPO/VPOEntry.aspx?OptionID=301015000&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				    break;	           	
            		case 'HIS':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QR/FeedbackList.aspx?OptionID=<%=strOptionID%>&POItemDtlRowID="+jRowID+"");
            				break;
        		    case 'ITEM' :     // Item
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;		
        		    case 'SET':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
        				    break;
        		    case 'TNA':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SamplingTnA.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strpRowID%>");
        				    break;
        		    case 'CAL':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID=301016000&POItemRowID="+jRowID+"");
        				    break;
        		    case 'SPECS':
        		            window.open("SmplTechSpec.aspx?OptionID=<%=strOptionID%>&TemplateTypeID="+jType+"&SRID=<%=strpRowID%>&pRowID="+jRowID+"&Mode=<%=intMode%>","Image","toolbars=no, scrollbars=no, status, width=480, height=200");
        				    break;		
        		    case 'AWB':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselAWBEntry.aspx?OptionID=301034000&HdrID="+jRowID+"&pRowID="+jType+"");
        				    break;
        		    case 'VESSEL':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselEntry.aspx?OptionID=301034000&pRowID="+jRowID+"&EntryMode=1");
        				    break;
                    case 'CLMNAV':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimNav.aspx?OptionID=301042000&SelectPayDtlID="+jRowID+"&Mode=2&Param=");
                            break;
                    case 'CLM' : 
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimEntry.aspx?OptionID=301042000&pRowID="+jRowID+"&AddInvID="+jType+"&Mode=2&Param=");
                            break;
                    case 'CLM' :
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimEntry.aspx?OptionId=301042000&AddInvID='+jRowID+'&Mode=2&Param=','_blank','toolbar=no, status=yes, scrollbars");
                            break;
   			        default :
			                window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
		               }
			    return;
	        }
         function PrintDOC(jDocID, jMode,jModule)
		    { 
		        if(jMode > 0)
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strpRowID%>&module="+jModule+"&rptType="+jDocID+"");
		            else
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&rptType="+jDocID+"");
		    }
         function CallHistory()
		    { 
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/ColorHistory.aspx?OptionID=<%=strOptionID%>&AssoID=<%=strpRowID%>&AssoType=22&Type=ST","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
		    }
    	//---Calling More Details, Comments, Mandatory Enclosures & Enclosures---    
        function CallCompliance(jCustID, jVendID)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceCustomerVendor.aspx?OptionID=<%=strOptionID%>&CustomerID="+jCustID+"&VendorID="+jVendID+"","_blank","toolbar=no, status=yes, scrollbars");
            }
        function CallMoreDetails()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/UDPs/UDPEntry.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=66&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallComments()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=66&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallMandEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/MandatoryEnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=66&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&IsMandatory=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            }
        function CallEnclosures()
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=66&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"),3) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            } 
	    function ConfirmInvDelete()
			{
			    var InvNo, jMsg='';
			    InvNo = '<%=Trim(dtHdr.Rows(0).Item("InvoiceNo"))%>';
			       {
			            jMsg = 'Are you sure to DELETE the Invoice No. "' + InvNo +'"';
			       } 
			    if(!IsBlank(jMsg) && !confirm(jMsg)) return false;
                return true;
			}

        //Added by Amit Tiwari On 26-Mar-2015 For Print Option  
       function PrintDocs(jrptType,jRowID,jModule,jMode) {
	    if(jMode > 0)
        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&module="+jModule+"&rptType="+jrptType+"");
	    else
    	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jrptType+"");
	    }
    //=== End Masters / Help =============================================================
        </script>
    </div>
    <form id='Form1' method='post' runat='server'>
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <!--============== Invoice Header =================================================================-->
    <table cellpadding='2' cellspacing='0' width='100%' border='0'>
     <%  'Apply Header Footer 23June2015(By DK)
         FrontObject.GetPageHeader("VPOInvoiceEntry", False, False, 6, 1, "<a id='Top'>&nbsp;Invoice Details</a>", "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:CloseME() />&nbsp;")%>
        
        <tr height='26'>
            <td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
            <td nowrap colspan='6' align='right' class="BorderBottom BorderRight">
                <table cellpadding="0" cellspacing="0" width="100%" border="0">
                    <tr>
                        <td nowrap align="right">
                            &nbsp;
                        </td>
                        <% If mnuDocPrint.DisplayVisible Then%>
                        <td style="width: 100%; height: 15px; text-align: right;">
                            <cc1:C1Menu ID="mnuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500"
                                CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" ExpandAnimation="UnFold"
                                VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" />
                        </td>
                        <%End If%>
                    </tr>
                </table>
            </td>
        </tr>
        <!----- Asso. Invoice No, Order Type, & Date ----------------------->
        <tr>
            <td colspan='2' class="BorderLeft BorderRight BorderBottom questext2" nowrap="nowrap"
                valign="middle" width="2%">
                <%Response.Write("&nbsp;Asso. Invoice No. <sup>*</sup>")%>
            </td>
            <td class="BorderRight BorderBottom" width="38%">
                <%Response.Write("<input type='text' id='txtAssoInvNo' name='txtAssoInvNo' maxlength=50 class='InputNoBorder questext2 Bold' " & IIf(intMode > 0, " ", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("VendorInvoiceNo"), "'", "&#39;") & "' style='width: 100%'/>")%>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="2%">
                <%
                    Response.Write("&nbsp;Order Type&nbsp;")
                %>
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <%Response.Write("<label id='lblAssoType' name='lblAssoType' class='InputNoBorder questext2 Bold' style='width: 100%'>" & Replace(dtHdr.Rows(0).Item("AssoTypeDescr"), "'", "&#39;") & "</label>")%>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="12%">
                &nbsp;Invoice Date<sup>*</sup>
            </td>
            <td class="BorderRight BorderBottom" width="18%">
                <%
                    Response.Write(FrontObject.GetC1DateTextHTML("txtInvDate", "hdInvDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvoiceDate")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                %>
            </td>
        </tr>

        <tr>
            <td nowrap width="2%" colspan="2" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;Temp Invoice No &nbsp;
            </td>
            <td width="20%" class="BorderRight BorderBottom questext2">
            <% 
                Response.Write("<input type='text' id='txttempInvNo' name='txttempInvNo' readonly value='" & Replace(dtHdr.Rows(0).Item("TempInvoiceNo"), "'", "&#39;") & "' maxlength=50 class='InputNoBorder questext2 Bold' style='width: 100%' TabIndex='1' />")
            %>
            </td>
            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;Invoice No &nbsp;
            </td>
            <td width="20%" class="BorderRight BorderBottom questext2">
            <% 
                Response.Write("<input type='text' id='txtInvNo' name='txtInvNo' maxlength=50 class='InputNoBorder questext2 Bold' " & IIf(blnInvNoAutoGenerate, "readonly", " ") & " value='" & Replace(dtHdr.Rows(0).Item("InvoiceNo"), "'", "&#39;") & "' style='width: 100%' TabIndex='3' />")
            %>
            </td>
            <td nowrap width="2%" colspan="" class="BorderRight BorderBottom questext2" valign="middle">
                &nbsp;&nbsp;
            </td>
            <td width="20%" class="BorderRight BorderBottom questext2">
            <% 
                'Response.Write("<input type='text' id='txttempInvNo' name='txttempInvNo' readonly value='" & Replace(dtHdr.Rows(0).Item("TempInvoiceNo"), "'", "&#39;") & "' maxlength=50 class='InputNoBorder questext2 Bold' style='width: 100%' TabIndex='1' />")
            %>
            </td>
        </tr>

        <!----- Company, Associate Name  ----------------------->
        <tr>
            <td colspan='2' class="BorderLeft BorderRight BorderBottom questext2" nowrap="nowrap"
                valign="middle" width="2%">
                <%
                    Response.Write("<input type='hidden' name='txtVPOType' id='txtVPOType' value='" & dtHdr.Rows(0).Item("OrderTypeID") & "' />")
                    Response.Write("<input type='hidden' name='txtVendorID' id='txtVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
                    Response.Write("<input type='hidden' name='txtCompanyID' id='txtCompanyID' value='" & dtHdr.Rows(0).Item("CompanyID") & "' />")
                    Response.Write("&nbsp;Company&nbsp;")
                %>
            </td>
            <td class="BorderRight BorderBottom" width="38%">
                <% 
                    Response.Write("<a class='AncHomePage' href='javascript:OpenAssEntry(2," & Chr(34) & "" & Chr(34) & ")'>")
                    Response.Write("" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
                %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="2%">
                <%
                    Response.Write("&nbsp;Associate Name&nbsp;")
                %>
            </td>
            <td class="BorderRight BorderBottom" width="28%">
                <%
                    If dtHdr.Rows(0).Item("OrderTypeID") = "01" Then
                        Response.Write("<a class='AncHomePage' href='javascript:OpenAssEntry(01," & Chr(34) & "" & Chr(34) & ")'>")
                        Response.Write("" & dtHdr.Rows(0).Item("VendorName") & "</a>")
                    ElseIf dtHdr.Rows(0).Item("OrderTypeID") = "11" Then
                        Response.Write("<a class='AncHomePage' href='javascript:OpenAssEntry(11," & Chr(34) & "" & Chr(34) & ")'>")
                        Response.Write("" & dtHdr.Rows(0).Item("VendorName") & "</a>")
                    ElseIf dtHdr.Rows(0).Item("OrderTypeID") = "31" Then
                        Response.Write("<a class='AncHomePage' href='javascript:OpenAssEntry(31," & Chr(34) & "" & Chr(34) & ")'>")
                        Response.Write("" & dtHdr.Rows(0).Item("VendorName") & "</a>")
                    ElseIf dtHdr.Rows(0).Item("OrderTypeID") = "36" Then
                        Response.Write("<a class='AncHomePage' href='javascript:OpenAssEntry(36," & Chr(34) & "" & Chr(34) & ")'>")
                        Response.Write("" & dtHdr.Rows(0).Item("VendorName") & "</a>")
                    End If
                 %>
            </td>
            <td class="BorderRight BorderBottom questext2" nowrap="nowrap" valign="middle" width="12%">
                <%
                    If strVPOTypeID = "11" Then Response.Write("Process")
                    If strVPOTypeID = "31" Or strVPOTypeID = "36" Then Response.Write("Production Activity")
                    %>
            </td>
            <td class="BorderRight BorderBottom" width="18%">
                 <%
                     If strVPOTypeID = "31" Or strVPOTypeID = "36" Or strVPOTypeID = "11" Then Response.Write(dtHdr.Rows(0).Item("PActivityDS"))
                    %>
            </td>
        </tr>
    </table>
    <!--===================================================================================================-->

    <table border="0" cellpadding="0" cellspacing="0" width="100%">
        <tr>
            <td class='FourPX' colspan='20'>&nbsp;</td>
        </tr>
        <tr>
            <td class='FourPX' colspan='20'>&nbsp;</td>
        </tr>
        <tr>
            <td class='FourPX' colspan='20'>&nbsp;</td>
        </tr>
        <tr bgcolor='lightyellow'>
            <td align='center' valign='middle' colspan='20'>&nbsp;</td>
        </tr>
        <tr>
            <td class='FourPX' colspan='20'>&nbsp;</td>
        </tr>
        <tr>
            <td class='FourPX' colspan='20'>&nbsp;</td>
        </tr>
    </table>
    <!--===== TabList Container Div Start =====================================================================-->
    <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>" >
    <%
        DisplayItemDetails()
    %>
   
    <br />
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
        Response.Write("<textarea id='txtRemarks'  " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Enter Remark") & "  name='txtRemarks' TabIndex='76' rows='5' class='inputNoBorder questext' style='width:100%' onblur='javascript:CheckTextAreaLength(this,1000)' >" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "&#39;") & "</textarea>")
        Response.Write("</td>")
        Response.Write("</tr>")
        Response.Write("<tr><td colspan='8' class='NinePx'>&nbsp;</td></tr>")
        Response.Write("</table>")
    %>
    <!--===================================================================================================-->
   
    </div>
    <!--===============================================================================================-->
    <!--==== Invoice Footer ===============================================================================-->
     <br />
        <br />
        <% 'Apply Header Footer 23June2015(By DK)
            FrontObject.GetPageFooter("VPOInvoiceEntry", False, True, 1, 1, "<div class='XXSmall Italic'>" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font></div>")
         %>

    
    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server"
        class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden"
        tabindex='72' />
	<input type="submit" id="btnHold" name="btnHold" value="Hold..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
	<input type="submit" id="btnClose" name="btnClose" value="Close..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
    <input type="submit" id="btnCancel" name="btnCancel" value="Cancel..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
	<input type="submit" id="btnDelete" name="btnDelete" value="Delete..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
	<input type="button" id="btnRework" name="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
    <input type="submit" id="btnApprove" name="btnApprove" value="Approve..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>

    <input type="hidden" id="hdInvoicePackDetails_Save" name="hdInvoicePackDetails_Save" />
    <input type="hidden" id="hdDtlValues" name="hdDtlValues" />
    <input type='hidden' id='hdInvRowID' name='hdInvRowID' value='<%=strpRowID%>' />
    <input type="hidden" name='hdRefresh' id='hdRefresh' />
    <input type="hidden" name='hdLinkInvoiceToVessel' id='hdLinkInvoiceToVessel' value='' />
    <input type="hidden" id="hdAddPOItemID" name="hdAddPOItemID" />
    <input type="hidden" name='hdRemoveItem' id='hdRemoveItem' />
    <input type="hidden" name="txtCurencyID" id="txtCurrencyID" />
    <input type="hidden" name="txtShipViaID" id="txtShipViaID" />
    <%--<input type="hidden" name="hdPOLogStatusID" id="hdPOLogStatusID" value="<%=dtHdr.Rows(0).Item("POLogStatusID") %>" />--%>
    <%--<input type="hidden" id="hdChangeReason" name="hdChangeReason" value="<%=dtHdr.Rows(0).Item("POLogStatusChangeID") & "|" & dtHdr.Rows(0).Item("POLogStatusChangeDescr") %>" />--%>
    <input type='button' id='btnClaimSettle_OnSelected' name='btnClaimSettle_OnSelected'
        onclick='SelectClaimSettle_Add()' class="InputButtonBorder XXSmall" style='display: none' />
    <input type='hidden' name='txtSelectClaimSettleText' id='txtSelectClaimSettleText'
        value='' />
    <input type='hidden' id='txtSelectClaimSettleID' name='txtSelectClaimSettleID' value='' />
    <input type='hidden' id='txtSelectClaimSettleInvID' name='txtSelectClaimSettleInvID'
        value='' />
    <input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 0px;height: 0px; visibility: hidden" type="Submit" />

    <!-------------------------------------------->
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
