<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InvoiceDBKEntry" CodeFile="InvoiceDBKEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCampaignEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
		<script type="text/javascript" language="javascript">

	// ================= DBK Value Computation ====================================================
	    function SetTaxPage(jIdx)
	        {
			    var jTaxAmount;
			    if(document.Form1.txtItemTaxPage == null) return;
			    if(document.Form1.txtItemTaxPage.length == null) 
			            {
				            // document.Form1.txtItemTaxPage.value = '';
				            document.Form1.txtItemTaxPage.style.visibility = ( document.Form1.chkItemTaxPage.checked ? 'hidden' : '');
				            document.Form1.txtItemDBKAmount.style.visibility = ( document.Form1.chkItemTaxPage.checked ? 'hidden' : '');
				            if(!document.Form1.chkItemTaxPage.checked) document.Form1.txtItemTaxPage.focus();
			            }
			        else
			            {
				            // document.Form1.txtItemTaxPage[jIdx].value = '';
				            document.Form1.txtItemTaxPage[jIdx].style.visibility = ( document.Form1.chkItemTaxPage[jIdx].checked ? 'hidden' : '');
				            document.Form1.txtItemDBKAmount[jIdx].style.visibility = ( document.Form1.chkItemTaxPage[jIdx].checked ? 'hidden' : '');
				            if(!document.Form1.chkItemTaxPage[jIdx].checked) document.Form1.txtItemTaxPage[jIdx].focus();
			            }
			    CalcTaxAmount(jIdx);
	        }
	    function CalcTaxAmount(jIdx)
	        {
			    var jTaxAmount=0;
			    if(document.Form1.txtItemTaxPage == null) return;
			    if(document.Form1.txtItemTaxPage.length == null) 
			            {
			                document.Form1.txtItemTaxPage.style.borderColor = ((getNumeric(document.Form1.txtItemTaxPage.value) > 0 || document.Form1.chkItemTaxPage.checked) ? '' : 'red');
				            if(!document.Form1.chkItemTaxPage.checked) jTaxAmount = roundfloat(getNumeric(document.Form1.txtItemForex.value) * getNumeric(document.Form1.txtItemTaxPage.value) / 100,2);
				            document.Form1.txtItemDBKAmount.value = ( jTaxAmount > 0 ? jTaxAmount : ''); 
			            }
			        else
			            {
			                document.Form1.txtItemTaxPage[jIdx].style.borderColor = ((getNumeric(document.Form1.txtItemTaxPage[jIdx].value) > 0 || document.Form1.chkItemTaxPage[jIdx].checked) ? '' : 'red');
				            if(!document.Form1.chkItemTaxPage[jIdx].checked) jTaxAmount = roundfloat(getNumeric(document.Form1.txtItemForex[jIdx].value) * getNumeric(document.Form1.txtItemTaxPage[jIdx].value) / 100,2);
				            document.Form1.txtItemDBKAmount[jIdx].value = ( jTaxAmount > 0 ? jTaxAmount : ''); 
			            }
			    CalcTotalDBKValues();
	        }
	    function CopyDBK(jAction, jIdx)
	        {
	            if(jAction != 1)
	                {
			            if(getInteger(document.Form1.hdCopyDBK.value) < 1 && document.Form1.hdItemDBKCommodityID.length != null) 
			                {
			                    var i;
			                    for(i=0;i<document.Form1.hdItemDBKCommodityID.length;i++)
			                        document.all.imgDBKPaste[i].style.visibility = '';
			                }
	                    document.Form1.hdCopyDBK.value = (jIdx+1);
	                    return;
	                }
	            // Paste
	            var jIdx0 = getInteger(document.Form1.hdCopyDBK.value)
	            if(jIdx0 < 1) return;
	            document.Form1.hdItemDBKSrNo[jIdx].value = document.Form1.hdItemDBKSrNo[jIdx0-1].value;
	            document.Form1.hdItemDBKCommodityID[jIdx].value = document.Form1.hdItemDBKCommodityID[jIdx0-1].value;
	            document.Form1.txtItemDBKPage[jIdx].value = document.Form1.txtItemDBKPage[jIdx0-1].value;
	            document.Form1.txtItemDBKRate[jIdx].value = document.Form1.txtItemDBKRate[jIdx0-1].value; 
	            document.Form1.hdItemDBKCommodityDescr[jIdx].value = document.Form1.hdItemDBKCommodityDescr[jIdx0-1].value;
	            document.all.tdItemDBKCommodityDescr[jIdx].innerHTML = document.all.tdItemDBKCommodityDescr[jIdx0-1].innerHTML;
	            document.all.tdItemDBKSrNo[jIdx].innerHTML = document.all.tdItemDBKSrNo[jIdx0-1].innerHTML;
	            
	            jDBKAmount1 = roundfloat(getNumeric(document.Form1.txtItemFOBLocal[jIdx].value) * getNumeric(document.Form1.txtItemDBKPage[jIdx].value) / 100,2);
	            jDBKAmount2 = roundfloat(getNumeric(document.Form1.txtNetWt[jIdx].value) * getNumeric(document.Form1.txtItemDBKRate[jIdx].value) / 1000,2);
	            if(jDBKAmount2 <= 0) jDBKAmount2 = jDBKAmount1;
	            document.Form1.txtItemDBKAmount[jIdx].value = ( (jDBKAmount1 < jDBKAmount2) ? jDBKAmount1 : jDBKAmount2 );
	            document.all.imgDBKCopy[jIdx].style.visibility = ( IsBlank(document.Form1.hdItemDBKCommodityID[jIdx].value) ? 'hidden' : '' );
			    CalcTotalDBKValues();
	        }
		function OpenDBKHelp(jIdx)
			{
			    if(document.Form1.hdItemDBKCommodityID == null) return;

                var txtID = 'hdItemDBKCommodityID';
                var txtText = 'txtItemDBKSrNo1';

			    if(document.Form1.hdItemDBKCommodityID.length != null) 
		            {
		                txtID = 'hdItemDBKCommodityID[' + jIdx + ']';
		                txtText = 'txtItemDBKSrNo1[' + jIdx + ']';
		            }
				window.open("../helps/HelpForm.aspx?HelpNo=833&IdField="+txtID+"&TextField="+txtText+"&TextAlso=T");
			}

		function GetDBKValues(jIdx)
			{
			    var jDBKAmount1, jDBKAmount2;
			    if(document.Form1.hdItemDBKCommodityID == null) return;
			    if(document.Form1.hdItemDBKCommodityID.length == null) 
			            {
			                if(IsBlank(document.Form1.txtItemDBKSrNo1.value)) return;

				            document.Form1.hdItemDBKSrNo.value=document.Form1.txtItemDBKSrNo1.value;
				            document.Form1.txtItemDBKSrNo1.value = '';

				            var arr;
				            arr=document.Form1.hdItemDBKCommodityID.value.split('|');
				            if(arr.length<4) return;
				            document.Form1.hdItemDBKCommodityID.value=lTrim(arr[0]);
				            document.Form1.txtItemDBKPage.value=getNumeric(arr[1]);
				            document.Form1.txtItemDBKRate.value=getNumeric(arr[2]); 
				            document.Form1.hdItemDBKCommodityDescr.value=lTrim(arr[3]);
				            document.all.tdItemDBKCommodityDescr.innerHTML=lTrim(arr[3]) + '&nbsp;';
				            document.all.tdItemDBKSrNo.innerHTML=document.Form1.hdItemDBKSrNo.value;
				            
				            jDBKAmount1 = roundfloat(getNumeric(document.Form1.txtItemFOBLocal.value) * getNumeric(document.Form1.txtItemDBKPage.value) / 100,2);
				            jDBKAmount2 = roundfloat(getNumeric(document.Form1.txtNetWt.value) * getNumeric(document.Form1.txtItemDBKRate.value) / 1000,2);
				            if(jDBKAmount2 <= 0) jDBKAmount2 = jDBKAmount1;
				            document.Form1.txtItemDBKAmount.value = ( (jDBKAmount1 < jDBKAmount2) ? jDBKAmount1 : jDBKAmount2 );
				            
                            if(document.all.imgDBKCopy != null)
				                document.all.imgDBKCopy.style.visibility = ( IsBlank(document.Form1.hdItemDBKCommodityID.value) ? 'hidden' : '' );
				            // document.all.imgDBKPaste.style.visibility = ( IsBlank(document.Form1.hdItemDBKCommodityID.value) ? 'hidden' : '' );
			            }
			        else
			            {
			                if(IsBlank(document.Form1.txtItemDBKSrNo1[jIdx].value)) return;

				            document.Form1.hdItemDBKSrNo[jIdx].value=document.Form1.txtItemDBKSrNo1[jIdx].value;
				            document.Form1.txtItemDBKSrNo1[jIdx].value = '';

				            var arr;
				            arr=document.Form1.hdItemDBKCommodityID[jIdx].value.split('|');
				            if(arr.length<4) return;
				            document.Form1.hdItemDBKCommodityID[jIdx].value=lTrim(arr[0]);
				            document.Form1.txtItemDBKPage[jIdx].value=getNumeric(arr[1]);
				            document.Form1.txtItemDBKRate[jIdx].value=getNumeric(arr[2]); 
				            document.Form1.hdItemDBKCommodityDescr[jIdx].value=lTrim(arr[3]);
				            document.all.tdItemDBKCommodityDescr[jIdx].innerHTML=lTrim(arr[3]) + '&nbsp;';
				            document.all.tdItemDBKSrNo[jIdx].innerHTML=document.Form1.hdItemDBKSrNo[jIdx].value;
				            
				            jDBKAmount1 = roundfloat(getNumeric(document.Form1.txtItemFOBLocal[jIdx].value) * getNumeric(document.Form1.txtItemDBKPage[jIdx].value) / 100,2);
				            jDBKAmount2 = roundfloat(getNumeric(document.Form1.txtNetWt[jIdx].value) * getNumeric(document.Form1.txtItemDBKRate[jIdx].value) / 1000,2);
				            if(jDBKAmount2 <= 0) jDBKAmount2 = jDBKAmount1;
				            document.Form1.txtItemDBKAmount[jIdx].value = ( (jDBKAmount1 < jDBKAmount2) ? jDBKAmount1 : jDBKAmount2 );
				            
				            document.all.imgDBKCopy[jIdx].style.visibility = ( IsBlank(document.Form1.hdItemDBKCommodityID[jIdx].value) ? 'hidden' : '' );
				            // document.all.imgDBKPaste[jIdx].style.visibility = ( IsBlank(document.Form1.hdItemDBKCommodityID[jIdx].value) ? 'hidden' : '' );
			            }
			    CalcTotalDBKValues();
			}
			
		function CalcTotalDBKValues()
			{
			    var i, jToalDBKAmount=0;
			    if(document.Form1.txtItemDBKAmount == null || document.Form1.txtGDBKAmount == null) return;
			    if(document.Form1.txtItemDBKAmount.length == null) 
			            {
		                    jToalDBKAmount += getNumeric(document.Form1.txtItemDBKAmount.value);
			            }
			        else
			            {
			                for(i=0; i<document.Form1.txtItemDBKAmount.length; i++)
			                    jToalDBKAmount += getNumeric(document.Form1.txtItemDBKAmount[i].value);
			            }
				document.Form1.txtGDBKAmount.value = jToalDBKAmount;
			}
    // ============================================================================================
	
	// ===== Save =================================================================================
	function CallSubmit()					
		{	
			 var k, str = '', jFldSep = '!~|';
		     if(document.Form1.hdPOItemDtlID == null) return true;
		    
             if(document.Form1.hdPOItemDtlID.length == null)
                    {
                        str += ((str=='') ? "" : "|~!") + document.Form1.hdPOItemDtlID.value;
                        
			            str += jFldSep;
                        if(document.Form1.hdItemDBKCommodityID != null) 
			                str += document.Form1.hdItemDBKCommodityID.value;

			            str += jFldSep;
                        if(document.Form1.hdItemDBKSrNo != null) 
			                str += document.Form1.hdItemDBKSrNo.value;  
					    
			            str += jFldSep;
                        if(document.Form1.txtItemDBKPage != null) 
                            str += document.Form1.txtItemDBKPage.value;  
					    
			            str += jFldSep;
                        if(document.Form1.txtItemDBKRate != null) 
			                str += document.Form1.txtItemDBKRate.value;  
					    
			            str += jFldSep;
                        if(document.Form1.hdItemDBKCommodityDescr) 
			                str += document.Form1.hdItemDBKCommodityDescr.value;  

			            str += jFldSep;
                        if(document.Form1.txtItemTaxPage != null && document.Form1.chkItemTaxPage != null)
                            { 
                                if(document.Form1.chkItemTaxPage.checked)  str += 0;
                                else if( getNumeric(document.Form1.txtItemTaxPage.value) <= 0) str += -1;
                                            else str += document.Form1.txtItemTaxPage.value;  
			                }
			        }
                else
                    {
                        for(k=0;k<document.Form1.hdPOItemDtlID.length;k++)
                           {  
                                str += ((str=='') ? "" : "|~!") + document.Form1.hdPOItemDtlID[k].value;
		                        
					            str += jFldSep;
                                if(document.Form1.hdItemDBKCommodityID != null && document.Form1.hdItemDBKCommodityID[k] != null) 
					                str += document.Form1.hdItemDBKCommodityID[k].value;

					            str += jFldSep;
                                if(document.Form1.hdItemDBKSrNo != null && document.Form1.hdItemDBKSrNo[k] != null) 
					                str += document.Form1.hdItemDBKSrNo[k].value;  
							    
					            str += jFldSep;
                                if(document.Form1.txtItemDBKPage != null && document.Form1.txtItemDBKPage[k] != null)
                                    str += document.Form1.txtItemDBKPage[k].value;  
							    
					            str += jFldSep;
                                if(document.Form1.txtItemDBKRate != null && document.Form1.txtItemDBKRate[k] != null) 
					                str += document.Form1.txtItemDBKRate[k].value;  
							    
					            str += jFldSep;
                                if(document.Form1.hdItemDBKCommodityDescr != null && document.Form1.hdItemDBKCommodityDescr[k] != null) 
					                str += document.Form1.hdItemDBKCommodityDescr[k].value;  

					            str += jFldSep;
                                if(document.Form1.txtItemTaxPage != null && document.Form1.txtItemTaxPage[k] != null && document.Form1.chkItemTaxPage != null && document.Form1.chkItemTaxPage[k] != null)
                                    { 
                                        if(document.Form1.chkItemTaxPage[k].checked)  str += 0;
                                        else if( getNumeric(document.Form1.txtItemTaxPage[k].value) <= 0) str += -1;
                                                    else str += document.Form1.txtItemTaxPage[k].value;  
					                }
					        }
                    }
             document.Form1.hdInvPOItemDtl.value = str;	   
			 return true;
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
            		case 'SET':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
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
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselAWBEntry.aspx?OptionId=301034000&pRowID="+jType+"&HdrID="+jRowID+"&Mode=1&Param=");       //,"_blank","toolbar=no, status=yes, scrollbars");
            				break;					
        		    case 'VESSEL':
        		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselEntry.aspx?OptionID=301034000&pRowID="+jRowID+"&EntryMode=1");
        				    break;
				    default :
                            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","listColor","toolbars=no, scrollbars, status=no, width=560, height=400");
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
	                If Not Page.IsPostBack Then
        	        ''    Response.Write("   jsSetWindowPosition(800, screen.availHeight - 40, true);" & vbNewLine)
	                End If
                %>
			}
    //====End pLoad===============================================================================         
        </script>
    </div>

		<form id="Form1" method="post" runat="server" >
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td noWrap align='left' colspan='4'>&nbsp;Invoice <%=IIf(intPOTypeID = 26 Or intPOTypeID = 76, "Tax", "DBK")%> Details</td>
										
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

    		        ' ----- AWB / BL & Vessel Details --------------------------
    		        If Trim(dtHdr.Rows(0).Item("AWBNo")) <> "" Then
    		            Response.Write("<tr>")
    		            Response.Write("<td class='BorderLeft BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;AWB / BL&nbsp;</td>")
    		            Response.Write("<td class='BorderRight BorderBottom' width='38%'>")
    		            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "AWBENT" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VesselID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("AWBNo") & Chr(34) & ")' class='AncHomePage'>")
    		            Response.Write(dtHdr.Rows(0).Item("AwbBlNo"))
    		            If Trim(dtHdr.Rows(0).Item("hAwbNo")) <> "" Then Response.Write("&nbsp;(" & dtHdr.Rows(0).Item("hAwbNo") & ")")
    		            If Not IsDBNull(dtHdr.Rows(0).Item("AwbBlDate")) Then
    		                Response.Write("&nbsp;dated&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AwbBlDate"), intDtFormat))
    		            End If
    		            Response.Write("</a>&nbsp;")
    		            Response.Write("</td>")

    		            Response.Write("<td class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Vessel&nbsp;</td>")
    		            Response.Write("<td class='BorderRight BorderBottom questions' width='28%'>")
    		            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VESSEL" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VesselID") & Chr(34) & ")' class='AncHomePage'>")
    		            Response.Write(dtHdr.Rows(0).Item("VesselDescr") & "</a>&nbsp;")
    		            Response.Write("</td>")
    		            Response.Write("<td class='BorderRight BorderBottom questions' nowrap='nowrap' valign='middle' width='12%'>&nbsp;" & IIf(IsDBNull(dtHdr.Rows(0).Item("VesselActETD")), "ETD", "Sailed-out") & "&nbsp;</td>")
    		            Response.Write("<td class='BorderRight BorderBottom questions' width='18%'>")
    		            If Not IsDBNull(dtHdr.Rows(0).Item("VesselActETD")) Then
    		                Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VesselActETD"), intDtFormat))
    		            ElseIf Not IsDBNull(dtHdr.Rows(0).Item("VesselETD")) Then
    		                Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VesselETD"), intDtFormat))
    		            End If
    		            Response.Write("&nbsp;</td>")
    		            Response.Write("</tr>")
    		        End If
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

		        Response.Write("<input type='hidden' name='hdCopyDBK' id='hdCopyDBK' />")
                Response.Write("<input type='hidden' name='hdInvPOItemDtl' id='hdInvPOItemDtl' />")
			%>
		</form>
	</body>
</HTML>
