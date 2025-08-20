<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InvoicePOSizeEntry" CodeFile="InvoicePOSizeEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrinvoiceposizeentry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
		<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
		<script language="javascript">
	   	
	function CheckShipQty(jIndex)
	    {
	        if(document.Form1.txtShippedQty == null) return;
	        
	        if(document.Form1.txtShippedQty.length == null) 
	            {
	                document.Form1.txtShippedQty.value = getNumeric(document.Form1.txtShippedQty.value);
                        if(getNumeric(document.Form1.txtShippedQty.value) > getNumeric(document.Form1.txtOrderQty.value) - getNumeric(document.Form1.txtShippedTD.value))
                                document.Form1.txtShippedQty.style.color='red';
                            else
                                document.Form1.txtShippedQty.style.color='';
                }
            else
                {    
                    document.Form1.txtShippedQty[jIndex].value = getNumeric(document.Form1.txtShippedQty[jIndex].value);
                        if(getNumeric(document.Form1.txtShippedQty[jIndex].value) > getNumeric(document.Form1.txtOrderQty[jIndex].value) - getNumeric(document.Form1.txtShippedTD[jIndex].value))
                                document.Form1.txtShippedQty[jIndex].style.color='red';
                            else
                                document.Form1.txtShippedQty[jIndex].style.color='';
                }
	    }

    function CalcPriceChange(jIdx)
        {
            if(document.Form1.txtPricePerUnit == null) return;
            
            if(document.Form1.txtPricePerUnit.length == null) 
                    {
                        document.Form1.txtPricePerUnit.style.color = ( getNumeric(document.Form1.txtPricePerUnit.value) == getNumeric(document.Form1.txtOrderPricePerUnit.value) ) ? "" : "red";
                    }
                else
                    {    
                        document.Form1.txtPricePerUnit[jIdx].style.color = ( getNumeric(document.Form1.txtPricePerUnit[jIdx].value) == getNumeric(document.Form1.txtOrderPricePerUnit[jIdx].value) ) ? "" : "red";
                   }
        }
	
	function CallEntryFrm()
	    {
	        var str ='', jPrice=0, TotalQty=0, TotalValue=0, jAvgPrice=0;
	        if(document.Form1.hdSizeID != null) 
	            {
	                if(document.Form1.hdSizeID.length == null) 
	                    {
                            jPrice = getNumeric(document.Form1.txtPricePerUnit.value);
                            if( jPrice == getNumeric(document.Form1.txtOrderPricePerUnit.value)) jPrice = 0;
	                        str = document.Form1.hdSizeID.value
	                            + '~' + document.Form1.txtShippedQty.value
	                            + '~' + jPrice;
	                        TotalQty = getNumeric(document.Form1.txtShippedQty.value);
                            TotalValue += ( getNumeric(document.Form1.txtShippedQty.value) * getNumeric(document.Form1.txtPricePerUnit.value));
	                    }
	                else
	                    {
	                        for(i=0;i<document.Form1.hdSizeID.length;i++)
	                            {
	                                jPrice = getNumeric(document.Form1.txtPricePerUnit[i].value);
	                                if( jPrice == getNumeric(document.Form1.txtOrderPricePerUnit[i].value)) jPrice = 0;
	                                str += ((str=='') ? "" : "|")
	                                    + document.Form1.hdSizeID[i].value
	                                    + '~' + document.Form1.txtShippedQty[i].value
	                                    + '~' + jPrice;  
	                                TotalQty += getNumeric(document.Form1.txtShippedQty[i].value);
	                                TotalValue += ( getNumeric(document.Form1.txtShippedQty[i].value) * getNumeric(document.Form1.txtPricePerUnit[i].value));
	                            }
	                    }   
	            }
           if(TotalQty>0) jAvgPrice = TotalValue / TotalQty;
	       if(window.opener != null && window.opener.document.Form1 != null )
		        {
				    if(window.opener.document.Form1.hdSizeWiseQty != null)
				        {
				            <%
				              '  Response.Write("window.close();" & vbnewline)
				                Response.Write("window.opener.document.Form1.hdSizeWiseQty" & Iif(intIndex<0,"","[" & intIndex & "]") & ".value=str;" & vbnewline)
				                Response.Write("window.opener.document.Form1.txtShippedQty" & Iif(intIndex<0,"","[" & intIndex & "]") & ".value=TotalQty;" & vbnewline)
				                Response.Write("window.opener.document.Form1.txtAvgPricePerUnit" & Iif(intIndex<0,"","[" & intIndex & "]") & ".value=jAvgPrice;" & vbnewline)
				                Response.Write("window.opener.document.Form1.txtNetValue" & Iif(intIndex<0,"","[" & intIndex & "]") & ".value=TotalValue;" & vbnewline)
				                Response.Write("window.opener.document.Form1.txtParam.value=TotalQty+'|" & intIndex & "|'+TotalValue;" & vbnewline)
				                Response.Write("window.opener.document.Form1.txtParam.focus();" & vbnewline)
				            %>
				        }
				}
           window.close();
			
	    }    

	function back()
		{
			window.close();
		}

	function pload()
		{
		    if(document.Form1.txtShippedQty != null)
		        {
        		    if(document.Form1.txtShippedQty.length == null)
	                        document.Form1.txtShippedQty.focus();
                        else document.Form1.txtShippedQty[0].focus();
		        }
            <%
	            If Not Page.IsPostBack Then
        	        Response.Write("   jsSetWindowPosition(420, 360, true);" & vbNewLine)
	            End If
            %>
		}
        </script>
    </div>
		<form id="Form1" method="post" runat="server" >
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
			        <td nowrap align='left' colspan='2'>&nbsp;Size Break-Up&nbsp;</td>
					<td nowrap align="right" colspan='4'>&nbsp;
						<input type="button" name="btnUpdate" id="btnUpdate" value="Okay" class="InputTopButton" onclick="CallEntryFrm()" style="WIDTH: 40px; HEIGHT: 22px" tabindex='72'/>
						<input id="btnbck" class="InputTopButton" style="WIDTH: 40px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnbck" />
					</td>
				</tr>
            <%
                DisplayData()
            %>
			</table> 	
                   
		</form>
	</body>
</HTML>
