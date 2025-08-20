<%@ Page Language="VB" AutoEventWireup="false"  EnableEventValidation="false" CodeFile="VendorDebitNoteEntry.aspx.vb" Inherits="BuyerEaseBH.VendorDebitNoteEntry" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat="server"  >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
<div runat="server" >
<script type ="text/jscript" language="javascript">

	//-------- Select Invoices ------------------------------------------------------//
        function SelectAllInvoice()
            {
                var i;

                if(document.Form1.chkInvoice == null) return;

                if(document.Form1.chkInvoice.length == null) {
                  if(!document.Form1.chkInvoice.disabled) {
                      document.Form1.chkInvoice.checked = document.Form1.chkAllInvoice.checked;
                      SelectInvoice(0);
                                    }
                    }
                    else {
                        for(i=0;i<document.Form1.chkInvoice.length;i++) {
                        
                                if(!document.Form1.chkInvoice[i].disabled) {
                                        document.Form1.chkInvoice[i].checked = document.Form1.chkAllInvoice.checked;
                                        SelectInvoice(i);
                                    }
                            }
                    }
            }
        function SelectInvoice(jIdx)
            {
            
                var IsSelected=false;
                if(document.Form1.chkInvoice == null) return;
               
                if(document.Form1.chkInvoice.length == null)
                        {
                        
                            IsSelected = document.Form1.chkInvoice.checked;
                            //if(document.all.imgClaimSettleAdd != null)
                            
                            if(IsSelected)
                                {
                                   document.Form1.txtDtlDNAmount.value = parseFloat((document.Form1.txtDtlDNQty.value*document.Form1.hdRate.value)).toFixed(2);
                                }
                                 else
                                {
                                document.Form1.txtReceivedTD.value ="";
                                document.Form1.txtDtlDNAmount.readOnly =true;
                                document.Form1.txtDtlDNAmount.value ="";
                                }
                        }
                    else
                        {
                            IsSelected = document.Form1.chkInvoice[jIdx].checked;
                           if(IsSelected)
                                {
                                document.Form1.txtDtlDNAmount[jIdx].value =parseFloat((document.Form1.txtDtlDNQty[jIdx].value*document.Form1.hdRate[jIdx].value)).toFixed(2);
                                document.Form1.txtReceivedTD[jIdx].value = "";
                                }
                                else
                                {
                                document.Form1.txtReceivedTD[jIdx].value ="";
                                document.Form1.txtDtlDNAmount[jIdx].readOnly =true;
                                document.Form1.txtDtlDNAmount[jIdx].value ="";
                                }
                        }
                CalcTotalCalcDNAmount();
            }

        function CalcTotalCalcDNAmount()
            {
                var i, jTotalCalc=0, jTotal=0,jQty=0,jAmt=0;
                if(document.Form1.chkInvoice == null) return;
                
                if(document.Form1.chkInvoice.length == null)
                        {
                            if(document.Form1.chkInvoice.checked)
                                {
                                  
                                    document.Form1.txtDtlDNQty.value = getNumeric(document.Form1.txtDtlDNQty.value);
                                    jTotal += getNumeric(document.Form1.txtDtlDNAmount.value);
                                    jQty += getNumeric(document.Form1.txtDtlDNQty.value);
                                }
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                    if(document.Form1.chkInvoice[i].checked)
                                        {
                                            document.Form1.txtDtlDNQty[i].value = getNumeric(document.Form1.txtDtlDNQty[i].value);
                                            jTotal += getNumeric(document.Form1.txtDtlDNAmount[i].value);
                                            jQty += getNumeric(document.Form1.txtDtlDNQty[i].value);
                                           
                                        }
                                        
                                }
                        }
            jTotal = roundfloat(jTotal,2);
            document.Form1.txtDNAmount.value = jTotal;
            document.Form1.txtTotalQty.value = jQty;
            document.Form1.txtTotalAmt.value = jTotal;
            //document.Form1.txtTotalReceivedTD.value = jTotal;
            
        }

//        var jTotal =  
 function AutoComputeCommission()
            {
                var i;
                if(document.Form1.chkInvoice == null) return;
              
                if(document.Form1.chkInvoice.length == null)
                        {
                                    //document.Form1.txtDtlDNAmount.readOnly = document.Form1.chkAutoCompute.checked;
                                    if(document.Form1.chkInvoice.checked)
                                        {
                                             document.Form1.txtDtlDNAmount.value =getNumeric(document.Form1.txtDtlDNQty.value*document.Form1.hdRate.value);
                                        }
                        }
                    else
                        {
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                
                                if (document.Form1.chkInvoice[i].checked==false){ continue;}
                                    if(getNumeric(document.Form1.txtReceivedTD[i].value) <= 0)
                                        {
                                            //document.Form1.txtDtlDNAmount[i].readOnly = document.Form1.chkAutoCompute.checked;
                                          
                                            if(document.Form1.chkInvoice[i].checked)
                                                {
                                                     document.Form1.txtDtlDNAmount[i].value =getNumeric(document.Form1.txtDtlDNQty[i].value*document.Form1.hdRate[i].value);
                                                }
                                        }
                                }
                        }
                    CalcTotalCalcDNAmount();
            
        }
	//-------- Save Debit Note ------------------------------------------------------//
        function callSubmit(checkInvoice)
            {  
                <%If CommonFxn.CodeGenerationLogic.IsFeedable("82") Then %>
                if(IsBlank(document.Form1.txtDNNo.value))
                    { 
                      alert("Please specify <%=strDNNoCaption%> number.")
                      document.Form1.txtDNNo.focus();
                      return false;
                    }
                <%End If %>
                if(IsBlank(document.Form1.txtDNDt.value))
                    { 
                      alert("Please specify <%=strDNNoCaption%> date.")
                      document.Form1.txtDNDt.focus();
                      return false;
                    }
               if(document.Form1.cboCurrency!=null)
                 document.Form1.hdCurrencyID.value =document.Form1.cboCurrency.value;  
                if (!SaveDebitDetails(checkInvoice)) return false;

                return true;
            }    
            
        function SaveDebitDetails(checkInvoice)
            {
                var i, jSelectedCount=0, strAllInvoicesString='';

                if (document.Form1.chkInvoice == null) return false;

                if(document.Form1.chkInvoice.length == null)
                        {
                       
                            if(document.Form1.chkInvoice.checked && getNumeric(document.Form1.txtDtlDNAmount.value) > 0)
                                jSelectedCount += 1;
                            strAllInvoicesString = document.Form1.hdVpoHdrID.value
                                + '|' + document.Form1.hdPONO.value
                                + '|' + document.Form1.hdItemID.value
                                + '|' + document.Form1.txtDtlDNQty.value
                                + '|' + document.Form1.hdRate.value
                                + '|' + document.Form1.txtDtlDNAmount.value
                                + '|' + document.Form1.txtReceivedTD.value
                                + '|' + ( (document.Form1.chkInvoice.checked) ? 1 : 0); 
                        }
                    else
                        { 
                        
                            for(i=0;i<document.Form1.chkInvoice.length;i++)
                                {
                                
		                            if(document.Form1.chkInvoice[i].checked && getNumeric(document.Form1.txtDtlDNAmount[i].value) > 0)
		                                jSelectedCount += 1;
		                            strAllInvoicesString += ( IsBlank(strAllInvoicesString) ? "" : "~")
		                                + document.Form1.hdVpoHdrID[i].value
		                                + '|' + document.Form1.hdPONO[i].value
		                                + '|' + document.Form1.hdItemID[i].value
		                                + '|' + document.Form1.txtDtlDNQty[i].value
		                                + '|' + document.Form1.hdRate[i].value
                                        + '|' + document.Form1.txtDtlDNAmount[i].value
                                        + '|' + document.Form1.txtReceivedTD[i].value
		                                + '|' + ( (document.Form1.chkInvoice[i].checked) ? 1 : 0); 
                                }
                               
                        }
//                        if(checkInvoice)
//                        {
                            if(jSelectedCount < 1)
                                {
                                      document.Form1.hdSelectedInvoice.value = 0;
//                                    alert("Please select at least ONE invoice.")
//                                    return false;
                                }
                                else
                                {
                                      document.Form1.hdSelectedInvoice.value = 1;
                                }
//                        }
                document.Form1.hdSaveInvDtl.value = strAllInvoicesString;
              	return true; 	
            }
	//-------------------------------------------------------------------------------//
    function OpenVPDebitNoteReport(jRptType, jRowID, jOpenMode)
        {
                       // case 0: Report Viewer
            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jRptType+"");
                        
            
        }

	
	//-------------------------------------------------------------------------------//
	    function Close()
		    {
			    window.close();
		    }

		function pLoad()
		    {
		    if(document.Form1.cboCurrency != null)
		        {

		        }  

		        if(<%=Iif(blnRefresh,1,0)%>==1) window.opener.document.Form1.btnSearchGo.click();
		        if(<%=intCloseMe%>==1) Close();
                 <%If Not Page.IsPostBack Then%>
                    //	jsSetWindowPosition(940, screen.availHeight-20, true);
			    <%End If%>
		    }  
            

        </script>
</div>
    <form id="Form1"  method="post" runat="server" >
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
        <table cellpadding="2" cellspacing="0" width="100%" border="0">
			<tr class='GroupHead' height='26'>
				<td nowrap align="left" colspan="6"><a id="Top" class='GroupHead'>&nbsp;Vendor Debit Note</a></td>
				<td noWrap align="right">
					<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
				<input id='btnUpload' style='width: 0px; height: 0px; visibility: hidden' type='submit' value='Upload' name='btnUpload' runat='server' />
                </td>
			</tr>
			<tr height='26'>
                <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">&nbsp;
				  <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					<input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='72'/>
					<input type="submit" id="btnHold" name="btnHold" value="Hold" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
					<input type="submit" id="btnCancel" name="btnCancel" value="Cancel" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
					<input type="submit" id="btnClose" name="btnClose" value="Close" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
					<input type="submit" id="btnDelete" name="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
					<input type="submit" id="btnRework" name="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
                    <input type="submit" id="btnPageReload" name="btnPageReload" value="Refresh" runat="server" style="display: none; width: 0; height: 0" />
					<input type="submit" name="btnSubmitPaging" id="btnSubmitPaging" value="Update" runat="server" class="InputButtonBorder XXSmall" style="display: none; WIDTH: 0; HEIGHT: 0" />
				</td>
				<td align="right" colspan="2" class="BorderBottom" nowrap>&nbsp;</td>
                <td colspan="3" style="WIDTH: 70px; HEIGHT: 20px" class="BorderBottom" nowrap>
                    <cc1:C1Menu ID="C1MenuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                        ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                        VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
                </td>
			</tr>
			<!----- Row 1 ----------------------->
            <tr height='26'>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Company&nbsp;</td>
				<td colspan="1" width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
				        Response.Write("<a class='questions' href='#'>" & Trim(dtHdr.Rows(0).Item("Company").ToString) & "</a>&nbsp;")
				        
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Debit Note No.&nbsp;</td>
				<td width="28%" colspan="2" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
			            Response.Write("<input type='text' id='txtDNNo' name='txtDNNo' maxlength='50' value='" & Replace(dtHdr.Rows(0).Item("DNNo"),"'","&#39;") & "' " & IIf(intMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable("82"),"","readonly") & " class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='5' />")
				    %>
				</td>
                <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Date&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">
				    <%
				        Response.Write(FrontObject.GetC1DateTextHTML("txtDNDt", "hdDNDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
				    %>
				</td>
			</tr>

			<!----- Row 2----------------------->
			<tr height='26'>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Order Type&nbsp;</td>
				<td colspan="1" width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
				        Response.Write("<a class='questions' href='#'>" & Trim(dtHdr.Rows(0).Item("OrderType").ToString)& "</a>&nbsp;")
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Party&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    
				    <%
				        Response.Write("<a class='questions' href='#'>" & Trim(dtHdr.Rows(0).Item("Party").ToString) & "</a>&nbsp;")
				        
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Process&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">
				   
				</td>
			</tr>

			<!----- Row 3 ----------------------->
			<tr height='26'>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Ref. No.&nbsp;</td>
				<td colspan="1" width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
				        Response.Write("<input type='text' id='txtDNRefNo' name='txtDNRefNo' maxlength='50' value='" & Replace(dtHdr.Rows(0).Item("RefNo"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='4' />")
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Ref. Date&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				     <%
				        Response.Write(FrontObject.GetC1DateTextHTML("txtRefDt", "hdRefDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefDt")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Amount&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">
				    <%
				        Response.Write("<input type='text' id='txtDNAmount' name='txtDNAmount' maxlength='50' value='" & Math.Round(dtHdr.Rows(0).Item("Amount"),2) & "' readonly class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='4' />")
				    %>
				</td>
			</tr>

			<!----- Row 4 -------------------->
			<tr>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Invoice No&nbsp;</td>
				<td width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
				        Response.Write("<a class='questions' href='#'>" & Trim(dtHdr.Rows(0).Item("InvoiceNO").ToString) & "</a>&nbsp;")
				        
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Supp Inv No.&nbsp;</td>
				<td width="28%" align="left" valign="middle" align="left" colspan="4" class="BorderRight BorderBottom questext2 Bold">
				    <%
	    	             Response.Write("<a class='questions' href='#'>" & Trim(dtHdr.Rows(0).Item("InvoiceNO").ToString) & "</a>&nbsp;")
				    %>
				</td>
			</tr>
			<tr>
                <td colspan='7' class='FourPX BorderTopSilver'>&nbsp;</td>
            </tr>
		</table> 

		<!--========== Invoice Details  =======================================================================-->
	    <%
	        DisplayPODetails()
	    %>
			    
		<table cellpadding="0" cellspacing="0" width="100%" border="0">
	    	<!--- Remarks --------------------------------->
		    <tr class='silver' height="22">
		        <td colspan='2' class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver'>
		            <a id='Remarks' class='questext Bold SmallCaps' href='#Top'>&nbsp;Remarks</a></td>
	        </tr>
			<tr>
			    <td colspan="2" class="BorderLeftSilver BorderRightSilver BorderBottomSilver" width="100%" valign="Top">
			        <%
                        Response.Write("<textarea id='txtDNRemarks' name='txtDNRemarks'  rows='5' class='inputNoBorder questext2' style='width:100%' " & IIf(intMode > 0 , " onblur='javascript:CheckTextAreaLength(this,2000)' ", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("DNRemarks"), "'", "&#039;") & "</textarea>")
                    %>					
			    </td>
			</tr>
			<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>
			<tr>
				<td class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
				<td class="BorderPageBottom silver XXSmall Italic" align="right">
					<%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
				</td>
			</tr>
		</table>		
        
        <input type ="hidden" id="hdHdrRowID" name="hdHdrRowID" value='<%= strpRowID %>' />
        <input type="hidden" id="hdSaveInvDtl" name="hdSaveInvDtl" value='' />
        <input type="hidden" id="hdCurrencyID" name="hdCurrencyID" value='' />
        <input type="hidden" id="hdSelectedInvoice" name="hdSelectedInvoice" value='' />

        <input type='text' style='height:0px;width:0px;' name='txtSelectClaimSettleText' id='txtSelectClaimSettleText' onfocus='SelectClaimSettle_Add()' />
        <input type="hidden" id="txtSelectClaimSettleID" name="txtSelectClaimSettleID" value='' />
        <input type="hidden" id="txtSelectClaimSettleDNDtlID" name="txtSelectClaimSettleDNDtlID" value='' />
        <input type="hidden" id="hdnlogFile" name="hdnlogFile" runat="server" value='' />
        <input type="hidden" id="hdnFileLogID" name="hdnFileLogID" runat="server" value='' />
        <input type='hidden' id='hdSetCurrConvCaption' name='hdSetCurrConvCaption' value='' />              
        <input type='button' id='btnSetCurrConvCaption_OnSelected' name='btnSetCurrConvCaption_OnSelected' onclick='SetCurrConvCaption_OnSelected()' style='display:none'  />
        <input type='hidden' id='hdSearchPageForString' name='hdSearchPageForString' value='' />
        <input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='<%= intSelectedPage %>'/>
        <input type='hidden' id='hdPageSize' name='hdPageSize' value='<%= intPageSize %>'/>

        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
        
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
