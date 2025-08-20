<%@ Page Language="VB" AutoEventWireup="false" CodeFile="ClaimEntry.aspx.vb" Inherits="BuyerEaseBH.ClaimEntry" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
       	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">

<%--<div runat="server">
		<script type ="text/jscript" language="javascript">
           
		/************************** SELF **************************************************************************/
		    // ======================= Calculations ===========================================
//	         function BHAdjustBalance(obj, jIndex)       
//	            {
//	                var f=document.Form1;
//	                if(tblBHAdjust.records==1)
//	                    {
//	                        if(obj.checked)
//	                            f.txtBHAdjustedNow.value = Math.min( getNumeric(f.txtBHBalanceAmt.value) + getNumeric(f.txtBHAdjustedNow.value), getNumeric(f.txtBHAdjustedBalance.value));    
//	                        else
//	                            f.txtBHAdjustedNow.value = 0;
//	                    }
//	                else
//	                    {
//	                        if(obj.checked)
//	                            f.txtBHAdjustedNow[jIndex-1].value = Math.min( getNumeric(f.txtBHBalanceAmt.value) + getNumeric(f.txtBHAdjustedNow[jIndex-1].value), getNumeric(f.txtBHAdjustedBalance[jIndex-1].value));    
//	                        else
//	                            f.txtBHAdjustedNow[jIndex-1].value = 0;
//	                    }    
//	                CalcBHClaimBalance();    
//	            }
//	            
//	         function CalcBHChequeTotal()       
//	            {
//                    document.Form1.txtBHChqAmt.value = CalcArrayTotalEx(document.Form1.txtBreakUPBHChqAmt, document.Form1.chkRemoveBHCheque);
//                    CalcBHClaimBalance();    
//	            }
//            function CalcBHClaimBalance()
//                {
//                    var jTotalAdjustedAgainstInvoice, jTotalAdjusted;
//                    document.Form1.txtBHClaimAmt.value = getNumeric(document.Form1.txtBHClaimAmt.value);
//                    document.Form1.txtTotalClaimAmt.value = getNumeric(document.Form1.txtClaimAmt.value) + getNumeric(document.Form1.txtBHClaimAmt.value);
//                    document.Form1.txtBHChqAmt.value = getNumeric(document.Form1.txtBHChqAmt.value);
//                    document.Form1.txtBHOthersAmt.value = getNumeric(document.Form1.txtBHOthersAmt.value);
//                    
//                    TotalAdjustedAgainstInvoice = CalcArrayTotalEx(document.Form1.txtBHAdjustedNow, document.Form1.chkRemoveBHAdjustedClaim);
//                    jTotalAdjusted = TotalAdjustedAgainstInvoice + getNumeric(document.Form1.txtBHChqAmt.value) + getNumeric(document.Form1.txtBHOthersAmt.value);
//                    document.Form1.txtBHBalanceAmt.value = getNumeric(document.Form1.txtBHClaimAmt.value) - jTotalAdjusted;
//               }
		    // ================= End - Calculations ===========================================
		 
		    // ======================= Adjustment Details =====================================
//        function AddBHAdjusttoGrid()
//	        {
//	                var f=document.Form1, strVal, strText, stID, arr, jReturnValue='';
//	                if(IsBlank(f.txtBHAdjustHelp.value)) return;

//	                strVal = strTrans(f.txtBHAdjustHelp.value,'//','/');
//	                strID = strTrans(f.hdBHAdjustHelpID.value,'//','/');
//	                f.txtBHAdjustHelp.value="";
//	                f.hdBHAdjustHelpID.value="";
//	                
//	                arr = strID.split("|")

//                    if(f.hdBHAdjustRowID != null)
//					    {
//					        if(f.hdBHAdjustRowID.length == null)
//					            { 
//					                if(allTrim(f.hdBHAdjustRowID.value) == allTrim(arr[0]) )
//							            {
//							                tblBHAdjust.listIndex = 1;
//									        return false;
//								        }
//							    }
//						    else
//							    {
//								    for(i = 0; i < f.hdBHAdjustRowID.length; i++)
//									    {
//										    if(allTrim(f.hdBHAdjustRowID[i].value) == allTrim(arr[0]) )
//											    {
//												    tblBHAdjust.listIndex = i + 1;
//												    return false;
//											    }
//									    }
//							    }
//					    }

//	                jReturnValue = ClaimEntry.GetPreviousBHClaimAmount('<%=dtHdr.rows(0).Item("pRowID")%>', arr[0]);
//                    if(jReturnValue == null || IsBlank(jReturnValue.value)) return;
//	                strText = jReturnValue.value + '||||';
//	                tblBHAdjust.addItem(strTrans(strText, "'", "&#39;"),  "New"+tblBHAdjust.records, <%=intMode%>);
//            }
		    // ================= End - Adjustment Details =====================================		
        /*********************** END - SELF ***********************************************************************/

		/************************* VENDOR *************************************************************************/
	    // ======================= Calculations ===========================================
//	         function AdjustBalance(obj, jIndex)       
//	            {
//	                var f=document.Form1;
//	                if(tblAdjust.records==1)
//	                    {
//	                        if(obj.checked)
//	                            f.txtAdjustedNow.value = Math.min( getNumeric(f.txtBalanceAmt.value) + getNumeric(f.txtAdjustedNow.value), getNumeric(f.txtAdjustedBalance.value));    
//	                        else
//	                            f.txtAdjustedNow.value = 0;
//	                    }
//	                else
//	                    {
//	                        if(obj.checked)
//	                            f.txtAdjustedNow[jIndex-1].value = Math.min( getNumeric(f.txtBalanceAmt.value) + getNumeric(f.txtAdjustedNow[jIndex-1].value), getNumeric(f.txtAdjustedBalance[jIndex-1].value));    
//	                        else
//	                            f.txtAdjustedNow[jIndex-1].value = 0;
//	                    }    
//	                CalcClaimBalance();    
//	            }
//	            
	//         function CalcChequeTotal()       
//	            {
//                    document.Form1.txtChqAmt.value = CalcArrayTotalEx(document.Form1.txtBreakUPChqAmt, document.Form1.chkRemoveCheque);
//                    CalcClaimBalance();    
//	            }
	            
//             function CalcClaimBalance()
//                {
//                    var jTotalAdjustedAgainstInvoice, jTotalAdjusted;
//                    document.Form1.txtClaimAmt.value = getNumeric(document.Form1.txtClaimAmt.value);
//                    document.Form1.txtTotalClaimAmt.value = getNumeric(document.Form1.txtClaimAmt.value) + getNumeric(document.Form1.txtBHClaimAmt.value);
//                    document.Form1.txtChqAmt.value = getNumeric(document.Form1.txtChqAmt.value);
//                    document.Form1.txtOthersAmt.value = getNumeric(document.Form1.txtOthersAmt.value);
//                    
//                    TotalAdjustedAgainstInvoice = CalcArrayTotalEx(document.Form1.txtAdjustedNow, document.Form1.chkRemoveAdjustedClaim);
//                    jTotalAdjusted = TotalAdjustedAgainstInvoice + getNumeric(document.Form1.txtChqAmt.value) + getNumeric(document.Form1.txtOthersAmt.value);
//                    document.Form1.txtBalanceAmt.value = getNumeric(document.Form1.txtClaimAmt.value) - jTotalAdjusted;
//                }
		    // ================= End - Calculations ===========================================

    	
        </script>
</div>--%>
    <form id="Form1" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
        <table cellpadding="1" cellspacing="0" width="100%" border="0">
			<tr class='GroupHead' height='26'>
				<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;Claim</a></td>
				<td noWrap colspan="3" align="right">
					<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:CloseME()"/>&nbsp;
				</td>
			</tr>
			<tr height='26'>
            <td align="left" colspan="5" valign="top" class="BorderLeft BorderBottom">&nbsp;
				  <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				</td>	
				<td align="right" colspan="3" class="BorderRight BorderBottom" nowrap>&nbsp;
					<input type="button" name="btnUpdate" id="btnUpdate" value="Update" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72' onclick="callSubmit()" />
				</td>			
			</tr>
        </table> 

        <%
            DisplayHeader()
            DisplayItemRefDetails()
            DisplayPODetails()
            DisplayInvoiceDetails()
            DisplayAdjustmentDetails()
            DisplaySelfAdjustmentDetails()
            DisplayPOCommitmentDetails ()
            DisplayRemarks()

		    ' --- Footer ---------------------------------
	   	    Response.write("<table cellpadding='0' cellspacing='0' width='100%' border='0'>")
			    Response.write("<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>")
			    Response.write("<tr>")
				    Response.write("<td class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
				    Response.write("<td class='BorderPageBottom silver XXSmall Italic' align='right'>")
					    Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;")
				    Response.write("</td>")
			    Response.write("</tr>")
		    Response.write("</table>")		

		    Response.write("<input type='hidden' name='hdHdrRowID' id='hdHdrRowID' value='" & Trim(strpRowID) & "' />")
            Response.Write("<input type='hidden' name='hdGetValues' id='hdGetValues' />")
        %>		
		<input type="button" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px; display: none" tabindex='72'/>

        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>

          <%------------- Item Ref ------------------%>
            <input type='hidden' id='hdClaims_ItemRef_AddRowID' name='hdClaims_ItemRef_AddRowID' />
            <input type='text' id="hdClaims_ItemRef_AddRowDs" name="hdClaims_ItemRef_AddRowDs" style="width:0px; height:0px;visibility:hidden;" />
            <input type='hidden' id="hdClaims_ItemRef_SaveDtl" name="hdClaims_ItemRef_SaveDtl" />
            <input type='button' id='btnClaims_ItemRef_AddRow' name='btnClaims_ItemRef_AddRow' onclick='Claims_ItemRef_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />

            <%------------- PO -------------------------%>
            <input type='hidden' id='hdClaims_PO_AddRowID' name='hdClaims_PO_AddRowID' />
            <input type='text' id="hdClaims_PO_AddRowDs" name="hdClaims_PO_AddRowDs" style="width:0px; height:0px;visibility:hidden;" />
            <input type='hidden' id="hdClaims_PO_SaveDtl" name="hdClaims_PO_SaveDtl" />
            <input type='button' id='btnClaims_PO_AddRow' name='btnClaims_PO_AddRow' onclick='Claims_PO_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />
   
            <%------------- Invoice -------------------%>
            <input type='hidden' id='hdClaims_Invoice_AddRowID' name='hdClaims_Invoice_AddRowID' />
            <input type='text' id="hdClaims_Invoice_AddRowDs" name="hdClaims_Invoice_AddRowDs" style="width:0px; height:0px;visibility:hidden;" />
            <input type='hidden' id="hdClaims_Invoice_SaveDtl" name="hdClaims_Invoice_SaveDtl" />
            <input type='button' id='btnClaims_Invoice_AddRow' name='btnClaims_Invoice_AddRow' onclick='Claims_Invoice_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />

            <%------------- Adjustment - Vendor ------%>
            <input type='hidden' id='hdClaims_Adjustment_AddRowID' name='hdClaims_Adjustment_AddRowID' />
            <input type='text' id="hdClaims_Adjustment_AddRowDs" name="hdClaims_Adjustment_AddRowDs" style="width:0px; height:0px;visibility:hidden;" />
            <input type='hidden' id="hdClaims_Adjustment_SaveDtl" name="hdClaims_Adjustment_SaveDtl" />
            <input type='button' id='btnClaims_Adjustment_AddRow' name='btnClaims_Adjustment_AddRow' onclick='Claims_Adjustment_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />
    
            <%------------- Cheque - Vendor ---------------%>
            <input type='hidden' id='hdClaims_Cheque_AddRowID' name='hdClaims_Cheque_AddRowID' />
            <input type='text' id="hdClaims_Cheque_AddRowDs" name="hdClaims_Cheque_AddRowDs" style="width:0px; height:0px;visibility:hidden;" />
            <input type='hidden' id="hdClaims_Cheque_SaveDtl" name="hdClaims_Cheque_SaveDtl" />
            <input type='button' id='btnClaims_Cheque_AddRow' name='btnClaims_Cheque_AddRow' onclick='Claims_Cheque_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />
            
             <%------------- Adjustment - Self -----------%>
            <input type='hidden' id='hdClaims_BHAdjustment_AddRowID' name='hdClaims_BHAdjustment_AddRowID' />
            <input type='text' id="hdClaims_BHAdjustment_AddRowDs" name="hdClaims_BHAdjustment_AddRowDs" style="width:0px; height:0px;visibility:hidden;" />
            <input type='hidden' id="hdClaims_BHAdjustment_SaveDtl" name="hdClaims_BHAdjustment_SaveDtl" />
            <input type='button' id='btnClaims_BHAdjustment_AddRow' name='btnClaims_BHAdjustment_AddRow' onclick='Claims_BHAdjustment_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />
    
            <%------------- Cheque - Self --------------%>
            <input type='hidden' id='hdClaims_BHCheque_AddRowID' name='hdClaims_BHCheque_AddRowID' />
            <input type='text' id="hdClaims_BHCheque_AddRowDs" name="hdClaims_BHCheque_AddRowDs" style="width:0px; height:0px;visibility:hidden;" />
            <input type='hidden' id="hdClaims_BHCheque_SaveDtl" name="hdClaims_BHCheque_SaveDtl" />
            <input type='button' id='btnClaims_BHCheque_AddRow' name='btnClaims_BHCheque_AddRow' onclick='Claims_BHCheque_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />
            
            <%------------- Adjustment - PO -------------%>
            <input type='hidden' id='hdClaims_POCommitment_AddRowID' name='hdClaims_POCommitment_AddRowID' />
            <input type='text' id="hdClaims_POCommitment_AddRowDs" name="hdClaims_POCommitment_AddRowDs" style="width:0px; height:0px;visibility:hidden;" />
            <input type='hidden' id="hdClaims_POCommitment_SaveDtl" name="hdClaims_POCommitment_SaveDtl" />
            <input type='button' id='btnClaims_POCommitment_AddRow' name='btnClaims_POCommitment_AddRow' onclick='Claims_POCommitment_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />
    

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
