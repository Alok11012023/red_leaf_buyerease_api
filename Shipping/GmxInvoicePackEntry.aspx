<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GmxInvoicePackEntry" CodeFile="GmxInvoicePackEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrInvoicePackEntry" runat="server">
		<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
		<script type="text/javascript" language="javascript">
          function OpenColorHelp(iRow, itemHdrID) {
var HdField, txtField, searchon,ID,Value;

     ID = "hdInvRowID";
     Value = GetValueByID(ID);
     txtField = "txtColor_" + iRow;
     HdField = "hdColor_" + iRow;
     searchon = " PoItemHdrId='" + itemHdrID + "'";
 jsOpenHelp('1047',txtField,HdField,'',searchon);
 }
	//========================= Calculations====================================================== 	
		function CalcSetQty(jIdx, jCartonQty)
		    {
		        var i, objSetQty, tdPerCarton, tdTotal, jPack=0, jTot=0;
		        objSetQty = eval('document.Form1.txtSetQty' + jIdx);
		        tdPerCarton = eval('document.all.tdQtyPackedPerCarton' + jIdx);
		        tdTotal = eval('document.all.tdTotalQtyPacked' + jIdx);
		        if(objSetQty == null) return;
		        
		        if(objSetQty.length == null) 
		                {
		                    jPack = getNumeric(objSetQty.value) * jCartonQty;
		                    jTot = jPack * getNumeric(document.Form1.txtNoOfCarton.value);
		                    tdPerCarton.innerHTML = ( (jPack>0) ? jPack : "") + "&nbsp;"
		                    tdTotal.innerHTML = ( (jTot>0) ? jTot : "") + "&nbsp;"
		                }
		            else
		                {
		                    for(i=0;i<objSetQty.length;i++)
		                        {
		                            jPack = getNumeric(objSetQty[i].value) * jCartonQty;
		                            jTot = jPack * getNumeric(document.Form1.txtNoOfCarton.value);
		                            tdPerCarton[i].innerHTML = ( (jPack>0) ? jPack : "") + "&nbsp;"
		                            tdTotal[i].innerHTML = ( (jTot>0) ? jTot : "") + "&nbsp;"
		                        }
		                }
		    }
		function CalcQtyPerCarton(jIdx)
		    {
		        var jQtyPerCarton=0, jPack=0, jBal=0;
		        if(document.Form1.txtQtyPerCarton == null) return;
		        
		        if(document.Form1.txtQtyPerCarton.length == null) 
		                {
		                    jQtyPerCarton = getNumeric(document.Form1.txtQtyPerCarton.value);
		                    document.Form1.txtQtyPerCarton.value = jQtyPerCarton;
		                    jPack = jQtyPerCarton * getNumeric(document.Form1.txtNoOfCarton.value);
		                    jBal = getNumeric(document.Form1.txtInvoicedQty.value) - getNumeric(document.Form1.txtPackedTD.value) - jPack;
		                    document.Form1.txtPackedQty.value = (jPack>0 ? jPack : '');
		                    document.Form1.txtBalanceQty.value = (jBal>0 ? jBal : '');
		                    document.Form1.txtBalanceQty.style.color = ( getNumeric(document.Form1.txtBalanceQty.value) < 0 ? 'red' : '');
		                }
		            else
		                {
		                    jQtyPerCarton = getNumeric(document.Form1.txtQtyPerCarton[jIdx].value);
		                    document.Form1.txtQtyPerCarton[jIdx].value = jQtyPerCarton;
		                    jPack = jQtyPerCarton * getNumeric(document.Form1.txtNoOfCarton.value);
		                    jBal = getNumeric(document.Form1.txtInvoicedQty[jIdx].value) - getNumeric(document.Form1.txtPackedTD[jIdx].value) - jPack;
		                    document.Form1.txtPackedQty[jIdx].value = (jPack != 0 ? jPack : '');
		                    document.Form1.txtBalanceQty[jIdx].value = (jBal != 0 ? jBal : '');
		                    document.Form1.txtBalanceQty[jIdx].style.color = ( getNumeric(document.Form1.txtBalanceQty[jIdx].value) < 0 ? 'red' : '');
		                }
		        CalcSetQty(jIdx, jQtyPerCarton);
		    }

		function CheckPOItemSize(jIdx)
		    {
		        var IsSelected, jToPack='';
		        if(document.Form1.txtQtyPerCarton == null) return;
		        
		        if(document.Form1.txtQtyPerCarton.length == null) 
		                {
		                    IsSelected = document.Form1.chkPOItemSize.checked;
		                    if(IsSelected)
		                            {
		                                jToPack = getNumeric(document.Form1.txtInvoicedQty.value) - getNumeric(document.Form1.txtPackedTD.value);
		                                if(getNumeric(document.Form1.txtNoOfCarton.value) > 0) jToPack = jToPack / getNumeric(document.Form1.txtNoOfCarton.value);
		                                jToPack = getInteger(jToPack);
		                            }
                            document.Form1.txtQtyPerCarton.value = jToPack;
                            document.Form1.txtQtyPerCarton.style.visibility = ( (IsSelected) ? '' : 'hidden');
                            document.Form1.txtPackedQty.style.visibility = ( (IsSelected) ? '' : 'hidden');
                            document.Form1.txtBalanceQty.style.visibility = ( (IsSelected) ? '' : 'hidden');
		                }
		            else
		                {
		                    IsSelected = document.Form1.chkPOItemSize[jIdx].checked;
		                    if(IsSelected)
		                            {
		                                jToPack = getNumeric(document.Form1.txtInvoicedQty[jIdx].value) - getNumeric(document.Form1.txtPackedTD[jIdx].value);
		                                if(getNumeric(document.Form1.txtNoOfCarton.value) > 0) jToPack = jToPack / getNumeric(document.Form1.txtNoOfCarton.value);
		                                jToPack = getInteger(jToPack);
		                            }
                            document.Form1.txtQtyPerCarton[jIdx].value = jToPack;
                            document.Form1.txtQtyPerCarton[jIdx].style.visibility = ( (IsSelected) ? '' : 'hidden');
                            document.Form1.txtPackedQty[jIdx].style.visibility = ( (IsSelected) ? '' : 'hidden');
                            document.Form1.txtBalanceQty[jIdx].style.visibility = ( (IsSelected) ? '' : 'hidden');
		                }
		        CalcQtyPerCarton(jIdx);
		    }
		    
		function CheckPOItem(jIdx)
		    {
		        var i, IsPOItemSelected, jPOItemID='';
		        if(document.Form1.txtQtyPerCarton == null) return;
		        
		        if(document.Form1.txtQtyPerCarton.length == null) 
		                {
		                    IsPOItemSelected = document.Form1.chkPOItem.checked;
                            document.Form1.chkPOItemSize.checked = IsPOItemSelected;
                            document.Form1.chkPOItemSize.style.visibility = 'hidden';
                            CheckPOItemSize(0);
		                }
		            else
		                {
		                    IsPOItemSelected = document.Form1.chkPOItem[jIdx].checked;
		                    jPOItemID = allTrim(document.Form1.hdPOItemHdrID[jIdx].value);
		                    for(i=jIdx;i<document.Form1.txtQtyPerCarton.length;i++)
		                        {
		                            if(allTrim(document.Form1.hdPOItemHdrID[i].value) == allTrim(jPOItemID))
		                                {
		                                    document.Form1.chkPOItemSize[i].checked = IsPOItemSelected;
                                            // document.Form1.chkPOItemSize[i].style.visibility = ( (IsPOItemSelected && !IsBlank(document.Form1.hdInvoicePOSizeDtlRowID[i].value)) ? '' : 'hidden');
                                            document.Form1.chkPOItemSize[i].style.visibility = ( (!IsBlank(document.Form1.hdInvoicePOSizeDtlRowID[i].value)) ? '' : 'hidden');
                                            CheckPOItemSize(i);
		                                }
		                                else break;
		                        }
		                }
		    }
		    
		function CheckPO(jIdx)
		    {
		        var i, IsPOSelected, jPOID='', jPOItemHdrID='';
		        if(document.Form1.txtQtyPerCarton == null) return;
		        
		        if(document.Form1.txtQtyPerCarton.length == null) 
		                {
		                    IsPOSelected = document.Form1.chkPO.checked;
		                    jPOID = allTrim(document.Form1.hdPOID.value);
                            document.Form1.chkPOItem.checked = IsPOSelected;
                            document.Form1.chkPOItem.style.visibility = 'hidden';
                            CheckPOItem(0);
		                }
		            else
		                {
		                    IsPOSelected = document.Form1.chkPO[jIdx].checked;
		                    jPOID = allTrim(document.Form1.hdPOID[jIdx].value);
		                    for(i=jIdx;i<document.Form1.txtQtyPerCarton.length;i++)
		                        {
		                            if(allTrim(document.Form1.hdPOID[i].value) == allTrim(jPOID))
		                                {
		                                    document.Form1.chkPOItem[i].checked = IsPOSelected;
                                            // document.Form1.chkPOItem[i].style.visibility = ( (IsPOSelected && allTrim(document.Form1.hdPOItemHdrID[i].value) != allTrim(jPOItemHdrID)) ? '' : 'hidden');
                                            document.Form1.chkPOItem[i].style.visibility = ( (allTrim(document.Form1.hdPOItemHdrID[i].value) != allTrim(jPOItemHdrID)) ? '' : 'hidden');
                                            CheckPOItem(i);
		                                }
		                                else break;
		                            jPOItemHdrID = allTrim(document.Form1.hdPOItemHdrID[i].value);
		                        }
		                }
		    }
	//===============End Calculations=============================================================	    
	
	// ===== Save =================================================================================	
	function CallSubmit()					
		{	
			 var k, str = '', jFldSep = '!~|';
             var j=0;
		     if(document.Form1.txtQtyPerCarton == null) return true;
		    
             if(document.Form1.txtQtyPerCarton.length == null)
                    {
                        str += ((str=='') ? "" : "|~!")
                       
                        if(document.Form1.hdInvPOItemDtlID != null) 
			                str += document.Form1.hdInvPOItemDtlID.value;
			            str += jFldSep;    
                        if(document.Form1.hdInvoicePOSizeDtlRowID != null) 
			                str += document.Form1.hdInvoicePOSizeDtlRowID.value;
			            str += jFldSep;    
			            if(document.Form1.txtQtyPerCarton != null) 
			                str += document.Form1.txtQtyPerCarton.value; 
                             str += jFldSep;  
                            var ID='hdColor_1' ;
							 str += document.Form1.ID.value;
			        }
                else
                    {
                        for(k=0;k<document.Form1.txtQtyPerCarton.length;k++)
                           {  
                           
                                str += ((str=='') ? "" : "|~!")
		                        
                                if(document.Form1.hdInvPOItemDtlID != null && document.Form1.hdInvPOItemDtlID[k] != null) 
					                str += document.Form1.hdInvPOItemDtlID[k].value;
					            str += jFldSep;
                                if(document.Form1.hdInvoicePOSizeDtlRowID != null && document.Form1.hdInvoicePOSizeDtlRowID[k] != null) 
					                str += document.Form1.hdInvoicePOSizeDtlRowID[k].value;
					            str += jFldSep;
                                if(document.Form1.txtQtyPerCarton != null && document.Form1.txtQtyPerCarton[k] != null) 
					                str += document.Form1.txtQtyPerCarton[k].value;
                                    str += jFldSep;                            
                                    if (k==0)
                                    {
                                    j=j+1;
                                    var ID='hdColor_'+j ;
							        str += GetValueByID(ID);
                                  
                                    } 
                                    else
                                    {
                                       if(document.Form1.hdInvPOItemDtlID[k-1].value!=document.Form1.hdInvPOItemDtlID[k].value)
                                        {
                                           j=j+1;
                                            var ID='hdColor_'+j ;
							                str += GetValueByID(ID);
                                         }
                                        else
                                         {
                                             var ID='hdColor_'+j ;
							                 str += GetValueByID(ID);
                                           }
                                     }
					        }
                    }
                    
             document.Form1.hdInvPOItemDtl.value = str;	   
			 return true;
		}	
	    function HideSetDetails()
	        {
                document.Form1.hdHideSetDetails.value = 1;
                document.Form1.btnUpdate.click(); 
	        }
	// ===== End - Save ===========================================================================
	
	//========================= Open Helps========================================================  
	 function OpenAssEntry(jAType)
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
            if(!IsBlank(jAssoID)) CallForm('ASSE', jAssoType, jAssoID);
        }

	    function CallForm(jGenID,jRowID, jType, jIndex)
			{
				switch (jGenID) {
        		    case 'ASSE' :     // Associate Entry
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID="+((jRowID=='91') ? "90" : "10")+"&OptionID="+((jRowID=='91') ? "301087000" : "301052000")+"&AssociateTypeID="+jRowID+"&AssoType=04&AssoID="+jType+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");           
        				    break;
            		case 'BPO':
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID="+jRowID+"&Param="); //,"_blank","toolbar=no, status=yes, scrollbars");
        				    break;	           	
            		case 'POI':
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=301015000&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
        				    break;	           	
            		case 'INVENT' :     // Invoice Entry
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=1|");       //,"list","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'AWBENT' :     // AWB Entry
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselAWBEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&HdrID="+jType+"&Mode=1&Param=");       //,"_blank","toolbar=no, status=yes, scrollbars");
            				break;					
            		default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","list","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;

    	    }	
		
	//========================= End Open Helps =================================================== 	

	//==== pLoad =================================================================================
		function back()
			{
				window.close();
			}	
		function pload()
			{
			    //-------------------------------------------------------------
			    
			    if(<%=intSaveSuccess%>==1) 
					{
						if(window.opener !=null && window.opener.document.Form1 != null && window.opener.document.Form1.btnSubmit != null)
								window.opener.document.Form1.btnSubmit.click();
						//window.close();
					}	
                <%
	                ''If Not Page.IsPostBack Then
        	        ''    Response.Write("   jsSetWindowPosition(800, screen.availHeight - 40, true);" & vbNewLine)
	                ''End If
                %>
			}
    //====End pLoad===============================================================================         
        </script>
    </div>
		<form id="Form1" method="post" runat="server" >
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td noWrap align='left' colspan='4'>&nbsp;Packing Details</td>
										
					<td noWrap colspan='2' align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnBack" TabIndex='20' />&nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom ">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td noWrap align="right" colspan='2' valign="top" class="BorderRight BorderBottom">&nbsp;
						<input id="btnUpdate" class="InputButtonBorder XXSmall" style="width: 60px; height: 20px" type="submit" value="Update" name="btnUpdate" runat="server" TabIndex='19' />&nbsp;
					</td>
				</tr>

    		    <!-- ============================== Header ================================== -->
    		    <%
    		        ' ----- Customer, Invoice No., & Invoice Date --------------------
    		        Response.Write("<tr>")
    		        Response.Write("<td class='BorderLeft BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Customer&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
    		        Response.Write("<a href='javascript:OpenAssEntry(0)' class='questions'>" & dtHdr.Rows(0).Item("Customer") & "</a>")
    		        Response.Write("<input type='hidden' name='txtCustomerID' id='txtCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' />")
    		        Response.Write("&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71")) & "&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom questions' width='28%'>")
    		        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("InvID") & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions Bold'>" & dtHdr.Rows(0).Item("InvNo") & "</a>")
    		        Response.Write("&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='12%'>&nbsp;Date&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom questions' width='18%'>")
    		        Response.Write("" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvDt"), intDtFormat, True) & "&nbsp;</td>")
    		        Response.Write("</tr>")

    		        ' ----- Vendor, L R, & ETD ---------------------------------
    		        Response.Write("<tr>")
    		        Response.Write("<td class='BorderLeft BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Vendor&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
    		        If Val(dtHdr.Rows(0).Item("POType")) > 20 Then    ' Sales Order
    		            Response.Write("<a href='javascript:OpenAssEntry(2)' class='questions'>" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
    		            If Val(dtHdr.Rows(0).Item("POType")) > 40 Then        ' Back-to-back Order
    		                Response.Write("<br /><a href='javascript:OpenAssEntry(1)' class='questions'>(" & dtHdr.Rows(0).Item("Vendor") & ")</a>")
    		            End If
    		        Else                            ' Coordination Order
    		            Response.Write("<a href='javascript:OpenAssEntry(1)' class='questions'>" & dtHdr.Rows(0).Item("Vendor") & "</a>")
    		        End If
    		        Response.Write("<input type='hidden' name='txtVendorID' id='txtVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
    		        Response.Write("<input type='hidden' name='txtCompanyID' id='txtCompanyID' value='" & dtHdr.Rows(0).Item("CompanyID") & "' />")
    		        Response.Write("&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;L R&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom questions' width='28%'>")
    		        Response.Write("" & Replace(dtHdr.Rows(0).Item("LRName"), "'", "&#39;") & "&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='12%'>&nbsp;ETD&nbsp;</td>")
    		        Response.Write("<td class='BorderRight BorderBottom questions' width='18%'>")
    		        Response.Write("" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat, True) & "&nbsp;</td>")
    		        Response.Write("</tr>")

    		        ' ----- Carton Series, No. Of Carton, & CBM ----------------
    		        Response.Write("<tr>")
    		        Response.Write("<td nowrap nowrap class='BorderLeft BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Carton Series&nbsp;</td>")
    		        Response.Write("<td nowrap nowrap valign='middle' class='BorderRight BorderBottom questions Bold' width='38%'>")
    		        Response.Write("" & Replace(Trim(dtHdr.Rows(0).Item("PerCartonSeries1")), "'", "&#39;") & "")
    		        Response.Write("&nbsp;to&nbsp;")
    		        Response.Write("" & Replace(Trim(dtHdr.Rows(0).Item("PerCartonSeries2")), "'", "&#39;") & "")
    		        Response.Write("&nbsp;</td>")
    		        Response.Write("<td nowrap class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;CBM&nbsp;</td>")
    		        Response.Write("<td nowrap class='BorderRight BorderBottom questions' width='28%'>")
    		        If dtHdr.Rows(0).Item("CBMPerCarton") > 0 Then Response.Write("" & Format(dtHdr.Rows(0).Item("CBMPerCarton"), "##,##0.###") & "&nbsp;per carton")
    		        Response.Write("&nbsp;</td>")
    		        Response.Write("<td nowrap class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='12%'>&nbsp;No. of<br />&nbsp;Cartons&nbsp;</td>")
    		        Response.Write("<td nowrap class='BorderRight BorderBottom questions' width='18%'>")
    		        If dtHdr.Rows(0).Item("NoOfCarton") > 0 Then Response.Write("" & Format(dtHdr.Rows(0).Item("NoOfCarton"), "##,##0") & "")
    		        Response.Write("<input id='txtNoOfCarton' name='txtNoOfCarton' type='hidden' value='" & Format(dtHdr.Rows(0).Item("NoOfCarton"), "0") & "' />")
    		        Response.Write("&nbsp;</td>")
    		        Response.Write("</tr>")

    		        ' ----- Dimensions, Gross Weight, & Net Weight -------------------
    		        Response.Write("<tr>")
    		        Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Dimensions&nbsp;</td>")
    		        Response.Write("<td nowrap class='BorderRight BorderBottom  questions' width='38%'>")
    		        Response.Write("" & Format(dtHdr.Rows(0).Item("CarDemLength"), "##,##0.##") & "")
    		        Response.Write("&nbsp;x&nbsp;")
    		        Response.Write("" & Format(dtHdr.Rows(0).Item("CarDemWidth"), "##,##0.##") & "")
    		        Response.Write("&nbsp;x&nbsp;")
    		        Response.Write("" & Format(dtHdr.Rows(0).Item("CarDemheight"), "##,##0.##") & "")
    		        Response.Write("&nbsp;" & IIf(dtHdr.Rows(0).Item("BoxDimnUnit") = 1, "inches", "cms") & "&nbsp;")
    		        Response.Write("&nbsp;</td>")
    		        Response.Write("<td nowrap class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Gross Weight&nbsp;</td>")
    		        Response.Write("<td nowrap class='BorderRight BorderBottom questions' width='28%'>")
    		        If dtHdr.Rows(0).Item("GrossWtPerCarton") > 0 Then Response.Write("" & Format(dtHdr.Rows(0).Item("GrossWtPerCarton"), "##,##0.###") & "&nbsp;Kgs per carton")
    		        Response.Write("&nbsp;</td>")
    		        Response.Write("<td nowrap class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='12%'>&nbsp;Net Wt&nbsp;</td>")
    		        Response.Write("<td nowrap class='BorderRight BorderBottom questions' width='18%'>")
    		        If dtHdr.Rows(0).Item("NetWtPerCarton") > 0 Then Response.Write("" & Format(dtHdr.Rows(0).Item("NetWtPerCarton"), "##,##0.###") & "&nbsp;Kgs")
    		        Response.Write("&nbsp;</td>")
    		        Response.Write("</tr>")
                %>
            </table>
	    	<!-- ============================== End Header ============================== -->
				
			<%
			    FillInvoicePOItemGrid()

                Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>")
                Response.Write("<tr>")
                Response.Write("<td colspan='6' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")

                Response.Write("<input type='hidden' name='hdInvPOItemDtl' id='hdInvPOItemDtl' />")
                Response.Write("<input type='hidden' name='hdHideSetDetails' id='hdHideSetDetails' />")
			%>
		</form>
	</body>
</HTML>
