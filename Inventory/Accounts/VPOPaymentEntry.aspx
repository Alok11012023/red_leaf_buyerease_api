<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VPOPaymentEntry" CodeFile="VPOPaymentEntry.aspx.vb" %>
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
	<body style="margin: 0 0 0 0" onload='pLoad()'>
    <div runat ="server" >
     <script type="text/javascript" language="javascript">

    function pLoad()
	{
		if(<%=intCloseMe%>==1)	window.close();
	}

    function OpenC1Window(InvHdrID) {
        jsC1Window_Show(jRootPath + "/Inventory/Accounts/AdvancePaymentHistory.aspx?OptionID=302049000&InvoiceHdrID="+ InvHdrID, 'Advanced Payment Details', 1, false, false, 550, 350);
    }
       
        // Calculate Balanced Amount
        function jsCalculateBalancedAmt() {
            var totalAmt, paidAmt, balancedAmt, balancedAmtID;
            totalAmt = GetValueByID('txtTotalAmt');
            paidAmt = GetValueByID('txtPaidAmt');
            balancedAmt = totalAmt - paidAmt;
            balancedAmtID = 'txtBalancedAmt'
            if (parseFloat(totalAmt)< parseFloat(paidAmt))
            {
            alert('Paid Amount should be less or equal to Total amount');
            balancedAmt=0;
            SetValueByID('txtPaidAmt', '', balancedAmt);
            }
            SetValueByID(balancedAmtID, '', balancedAmt);
        }



         function ShowCSTree(jCSID, jCSType, jCSReverse) {
            ShowTree(jCSID, jCSReverse);

            objEx =  GetObjectByID('ex' +jCSID);
            if(objEx == null ) return;
            
            var jCSShow = GetDisplayStyle(objEx);
            objEx = GetObjectByID('ancCaption' +jCSID);
            if(objEx != null ) objEx.style.fontWeight = (jCSShow ? 'bold' : 'normal');

            objEx = GetObjectByID('txtCSCost' +jCSType);
            if(objEx != null ) objEx.style.fontWeight = (jCSShow ? 'bold' : 'normal');
            
        }

        // For Validation
         function CallSaveButton()
         {
               if(document.getElementById("cboAssoType").value == "0")
               {
                  alert("Please select Order Type !"); 
                  document.getElementById("cboAssoType").focus(); //set focus back to control
                  return false;
              }

              if (IsBlank(document.Form1.hdPOListID.value))
              {
                alert("Please Select Invoice !");
		        return false;
		      }

		      if (IsBlank(document.Form1.txtPaymentDate.value))
		      {
                alert("Please Enter Payment Date !");
		        return false;
		      }

              if(document.getElementById("cboCurrency").value == "")
              {
                 alert("Please select Currency !");
                 document.getElementById("cboCurrency").focus();
                 return false;
              }

		      if (document.getElementById("txtTotalAmt").value == "") 
              {
		        alert("Please Enter Total Amount !");
		        document.getElementById("txtTotalAmt").focus();
		        return false;
		      }

		      if (document.getElementById("txtPaidAmt").value == "") 
              {
		        alert("Please Enter Paid Amount !"); 
		        document.getElementById("txtPaidAmt").focus(); 
		        return false;
		      }

              if (document.getElementById("cboPaymentMode").value == "") {
                  alert("Please select payment Mode !"); 
                  document.getElementById("cboPaymentMode").focus();
                  return false;
              }
              return true;
		 }
      
function OnChangeCurrency()
       {   
                    var sCurrencyDs = GetValueByID('cboCurrency', 'cbo');
                    SetValueByID('tdCurrencyDs', 'html', sCurrencyDs); 
}

function PrintDocs(jrptType,jRowID,jModule,jMode)
{
	    if(jMode > 0)
        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&module="+jModule+"&rptType="+jrptType+"");
	    else
    	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jrptType+"");
}

//          //--------Added By Vinay Kumar Rai---------------------------------------------
             function InvoiceSelected()
               {
               var jAmtString
               jAmtString = AjaxObj.GetAmountToBePaid(GetValueByID('hdPOListID')).value;
               SetValueByID('txtTotalAmt', '', jAmtString);
	           }           

function Close()
			{
				window.close();
			}
   </script>
   <script type="text/javascript">
       function ACN_AfterHeader(pRowID, OPtionID, OrderType, CompanyID, VendorID) {
if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnSearchGo != null) 
				    window.opener.document.Form1.btnSearchGo.click();
parent.location = 'VPOPaymentEntry.aspx?OptionID=' + OPtionID + '&Mode=1&pRowID=' + pRowID + '&OrderType=' + OrderType + '&CompanyID=' + CompanyID + '&VendorID=' + VendorID + '';
 return;
}
   </script>
    </div>
	<form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
		<table cellpadding="1" cellspacing="0" width="100%" border="0">
        <!--==================================Top Header=============================================================-->
        <%  FrontObject.GetPageHeader("VPOPaymentEntry", False, False, 5, 1, "Payment Entry", "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
				
        <!--==================================Top Header=============================================================-->

        <!--==================================Button Header=============================================================-->
                <tr height='26'>
                    <td align="right" colspan='6' valign="top"  class="BorderLeft BorderBottom">
           
                    
                    
                   

                     

                    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='72'/>
					<input type="submit" id="btnHold" name="btnHold" value="Hold" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
					<input type="submit" id="btnCancel" name="btnCancel" value="Cancel" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
					<input type="submit" id="btnClose" name="btnClose" value="Close" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
					<input type="submit" id="btnDelete" name="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
					<input type="submit" id="btnRework" name="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
                    <input type="submit" id="btnApprove" name="btnApprove" value="Approve" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60p; HEIGHT: 20px; visibility: hidden"/>

                    <div style=" text-align:right; width:auto; display: inline-block;">
                    <cc1:C1Menu ID="C1MenuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                        ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                        VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />  </div>
					</td>
                    
				</tr>
        <!--==================================Button Header=============================================================-->

       <% If lblErrorMsg.Visible Then %>	
				<tr>
					<td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
				</tr>
		<%end if%> 	

        <!--========== Header Start==========================================================================-->
        
         <!--==Order Type, Company, Payment Date-->
        <tr>
         <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;<a id="aCompany" class="questions">Company&nbsp;</a>&nbsp;</td>
         <td width="20%" class="BorderRight BorderBottom questext2">
       
         <%
             Response.Write(" <a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("CompanyID").ToString()) & Chr(34) & ")'>")
             Response.Write(Trim(dtHdr.Rows(0).Item("CompanyDS").ToString()))
              Response.Write("</a>")
             Response.Write("<input type='hidden' value='" & Trim(dtHdr.Rows(0).Item("CompanyID").ToString()) & "' name='hdCompanyID' id='hdCompanyID' >")
          %>
         </td>
         <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;Order Type&nbsp;</td>
          <td width="30%" class="BorderRight BorderBottom questext2">
         <% 
             Response.Write(Trim(dtHdr.Rows(0).Item("OrderDS").ToString()))
             Response.Write("<input type='hidden' value='" & Trim(dtHdr.Rows(0).Item("OrderType").ToString()) & "' name='hdOrderType' id='hdOrderType' >")
         %>
         </td>
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;Payment Date&nbsp;</td>
        <td nowrap width='20%' class="BorderRight BorderBottom questext2" >
			<%
			    'Response.Write(FrontObject.GetC1DateTextHTML("txtPaymentDate", "hdPaymentDate", "", True, iReadonlyMode > 0, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Payment Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Payment Date")))
			    Response.Write(FrontObject.GetC1DateTextHTML("txtPaymentDate", "hdPaymentDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PaymentDate")), , IsReadOnly < 1, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Payment Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, " Payment Date")))
			%>
		</td>
        </tr>

        <!--==Payment No, Party, Status-->
        <tr height='24px'>
        
        <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">   &nbsp;Payment No&nbsp;</td> 
	    <td width="20%" class="BorderRight BorderBottom questext2" >
        	 <%
			            Response.Write("<input type='text' id='txtPaymentNo' name='txtPaymentNo' maxlength='50' value='" & Replace(dtHdr.Rows(0).Item("PayMentNo"),"'","&#39;") & "' " & IIf(intMode < 1 And CommonFxn.CodeGenerationLogic.IsFeedable("73"),"","readonly") & " class='InputNoBorder questext2 Bold' style='width:90%' TabIndex='5' />")
			  %>
        </td>
        
        <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;Party&nbsp;</td>
        <td width='30%' class='BorderRight BorderBottom'>
        <%
            Response.Write(Trim(dtHdr.Rows(0).Item("VendorDS").ToString()))
            Response.Write("<input type='hidden' value='" & Trim(dtHdr.Rows(0).Item("VendorID").ToString()) & "' name='hdVendorID' id='hdVendorID' >")
        %>
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;Status&nbsp;</td>
         <td width='30%' class='BorderRight BorderBottom'>
         <%
             If intMode > 0 Then
                 Dim strValue, strToolTip As String
                 strValue = FrontObject.CommonStatus(Val(dtHdr.Rows(0).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                 strToolTip = ""
                 If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                     strToolTip = IIf(dtHdr.Rows(0).Item("Status") = "50" And Trim(dtHdr.Rows(0).Item("CancelReason")) <> "", "title='header=[Cancelled] body=[" & Replace(Trim(dtHdr.Rows(0).Item("CancelReason")), "'", "&#039;") & "]'", "")
                 End If
                 Response.Write("&nbsp;<span class='Bold'>" & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & "</span>")
                 Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strValue & "</sup></span>")

                 Response.Write("<br />&nbsp;<span class=NinePX'>-&nbsp;created on:&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("recAddDt")) & "</span>")
             
             End If
          %>
         </td>
         </tr>

        <!--==Total Amount, Payment Mode, Currency-->
        <tr>
          <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap> &nbsp;<a href="javascript:jsCallMasterForm('180', '')" class="questions">Currency</a>&nbsp;</td>
           <td width="20%" class="BorderRight BorderBottom">
           <asp:dropdownlist id="cboCurrency" runat="server" Height="22" width= "150" Font-Size="X-Small" TabIndex="26"></asp:dropdownlist>
				<%
				    If Not cboCurrency.Visible And cboCurrency.Items.Count > 0 Then
				        Response.Write("&nbsp;<span class='questext2'>" & cboCurrency.SelectedItem.Text & "</span>&nbsp;")
				    ElseIf Not cboCurrency.Visible Then
				        Response.Write("&nbsp;")
				    End If
				%>
           </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;Payment Mode&nbsp;</td> 
	    <td class="BorderRight BorderBottom">
        <asp:DropDownList ID="cboPaymentMode" Height="22" width= "150" AutoPostBack="false"  Font-Size="X-Small" runat="server" onchange='javascript:PaymentModeChange();'>
             </asp:DropDownList> 
              <input id='hdPaymentMode' type='hidden' name='hdPaymentMode' value='' />
          </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;Total Amount&nbsp;</td>
       
           <% 
	        Response.Write("<td width='20%' class='BorderRight BorderBottom questext2'>&nbsp;<input id='txtBalancedAmt'  name='txtBalancedAmt' class='InputNoBorder Bold'  type='text' value='" & Replace(Math.Round(dtHdr.Rows(0).Item("TotalAmt"), 2), "'", "&#39;") & "' readonly='readonly' /></td>")
        %>

      

        </tr>
        <%  
            'If cboPaymentMode.SelectedItem.Value <> "0" Then
            Response.Write("<tr>")
            'If cboPaymentMode.SelectedItem.Value = "DEL0000001" Then
            '    Response.Write("")
            'ElseIf cboPaymentMode.SelectedItem.Value = "DEL0000002" Then
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Check No.&nbsp;</td>")
            'ElseIf cboPaymentMode.SelectedItem.Value = "3" Then
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;DD No.&nbsp;</td>")
            'ElseIf cboPaymentMode.SelectedItem.Value = "4" Then
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Ref No.&nbsp;</td>")
            'ElseIf cboPaymentMode.SelectedItem.Value = "5" Then
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Ref No.&nbsp;</td>")
            'ElseIf cboPaymentMode.SelectedItem.Value = "6" Then
            Response.Write("<td id='RefNo' name='RefNo' nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Ref No.&nbsp;</td>")
                    
                
            'Response.Write("<td class='BorderRight BorderBottom'><input type='text' id='txtDDNo' name='txtDDNo' class='InputNoBorder questext2 Bold' value='' style='width: 460px' /></td>")
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Bank Name&nbsp;</td>")
            'Response.Write("<td class='BorderRight BorderBottom'><input type='text' id='txtDDBankName' name='txtDDBankName' class='InputNoBorder questext2 Bold' value='' style='width: 400px' /></td>")
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Check Date&nbsp;</td>")
            'Response.Write("<td width='28%' class='BorderRight BorderBottom'> ")
            ''Response.Write(FrontObject.GetC1DateTextHTML("txtDDDate", "hdDDDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PaymentDate")), , intMode > 0, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select DD Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, " DD Date")))
            'Response.Write(FrontObject.GetC1DateTextHTML("txtDDDate", "hdDDDate", CommonFxn.DateCheck.DateToString(DateTime.Now), , True, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select DD Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, " DD Date")))
            'Response.Write("</td>")
                
            'Response.Write("<td class='BorderRight BorderBottom'><input type='text' id='txtRTGSRefNo' name='txtRTGSRefNo' class='InputNoBorder questext2 Bold' value='' style='width: 460px' /></td>")
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Bank Name&nbsp;</td>")
            'Response.Write("<td class='BorderRight BorderBottom'><input type='text' id='txtRTGSBankName' name='txtRTGSBankName' class='InputNoBorder questext2 Bold' value='' style='width: 400px' /></td>")
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;RTGS Transfer Date&nbsp;</td>")
            'Response.Write("<td width='28%' class='BorderRight BorderBottom'> ")
            ''Response.Write(FrontObject.GetC1DateTextHTML("txtRTGSDate", "hdRTGSDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PaymentDate")), , intMode > 0, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select RTGS Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, " RTGS Date")))
            'Response.Write(FrontObject.GetC1DateTextHTML("txtRTGSDate", "hdRTGSDate", CommonFxn.DateCheck.DateToString(DateTime.Now), , True, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select RTGS Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, " RTGS Date")))
            'Response.Write("</td>")
                
            'Response.Write("<td class='BorderRight BorderBottom'><input type='text' id='txtNBRefNo' name='txtNBRefNo' class='InputNoBorder questext2 Bold' value='' style='width: 460px' /></td>")
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Bank Name&nbsp;</td>")
            'Response.Write("<td class='BorderRight BorderBottom'><input type='text' id='txtNBBankName' name='txtNBBankName' class='InputNoBorder questext2 Bold' value='' style='width: 400px' /></td>")
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;NB Transfer Date&nbsp;</td>")
            'Response.Write("<td width='28%' class='BorderRight BorderBottom'> ")
            ''Response.Write(FrontObject.GetC1DateTextHTML("txtNPTransferDate", "hdNBTransferDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PaymentDate")), , intMode > 0, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Net Banking Transfer Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, " Net Banking Transfer Date")))
            'Response.Write(FrontObject.GetC1DateTextHTML("txtNPTransferDate", "hdNBTransferDate", CommonFxn.DateCheck.DateToString(DateTime.Now), , True, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Net Banking Transfer Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, " Net Banking Transfer Date")))
            'Response.Write("</td>")
                
            'Response.Write("<td class='BorderRight BorderBottom'><input type='text' id='txtCCRefNo' name='txtCCRefNo' class='InputNoBorder questext2 Bold' value='' style='width: 460px' /></td>")
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Bank Name&nbsp;</td>")
            'Response.Write("<td class='BorderRight BorderBottom'><input type='text' id='txtCCBankName' name='txtCCBankName' class='InputNoBorder questext2 Bold' value='' style='width: 400px' /></td>")
            'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;CC Transaction Date&nbsp;</td>")
            'Response.Write("<td width='28%' class='BorderRight BorderBottom'> ")
            'Response.Write(FrontObject.GetC1DateTextHTML("txtCCDate", "hdCCDate", CommonFxn.DateCheck.DateToString(DateTime.Now), , True, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Credit Card Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, " Credit Card Date")))
            'Response.Write("</td>")
            'Else
            'Response.Write("")
            'End If
            'If cboPaymentMode.SelectedItem.Value <> "DEL0000001" Then
            Response.Write("<td id='RefNo1' name='RefNo1' class='BorderRight BorderBottom'>&nbsp;<input type='text' id='txtRefNo' name='txtRefNo' class='InputNoBorder questext2 Bold' value='" & Replace(dtHdr.Rows(0).Item("RefNo"), "'", "&#39;") & "'  /></td>")
            Response.Write("<td id='RefName' name='RefName' nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Bank Name&nbsp;</td>")
            Response.Write("<td id='RefName1' name='RefName1' class='BorderRight BorderBottom'>&nbsp;<input type='text' id='txtBankName' name='txtBankName' class='InputNoBorder questext2 Bold' value='" & Replace(dtHdr.Rows(0).Item("BankName"), "'", "&#39;") & "'  /></td>")
            Response.Write("<td id='RefDate' name='RefDate' nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Transaction Date&nbsp;</td>")
            Response.Write("<td id='RefDate1' name='RefDate1' width='28%' class='BorderRight BorderBottom'>&nbsp; ")
            Response.Write(FrontObject.GetC1DateTextHTML("txtTransDate", "hdTransDate", IIf(intMode > 0, CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TranDate")), ""), , True, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Transaction Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, " Transaction Date")))
            Response.Write("</td>")
            'End If
            Response.Write("</tr>")
            'Else
            '    Response.Write("")
            'End If
            %>
        <!--========== VPO Header End==========================================================================-->
        </table>  
        <br />
       
       <% InvoiceDetailSection()%>
       
          <br />
        <% 
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            '' --------------- Remarks ----------------------------------------------------->
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td nowrap align='left' colspan='7'>&nbsp;<a id='A1' class='questions Bold SmallCaps' href='#Top'>Remarks</a></td>")
            Response.Write("<td align='right' valign='middle'>&nbsp;&nbsp;<a href='#Top' class='AncHomePage XXSmall'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='8' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
            Response.Write("<textarea id='txtRemarks'  " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Enter Remark") & "  name='txtRemarks' TabIndex='76' rows='5' class='inputNoBorder questext' style='width:100%' onblur='javascript:CheckTextAreaLength(this,1000)' >" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='8' class='NinePx'>&nbsp;</td></tr>")
            Response.Write("</table>")
        %>
        <br /><br />
          <%  FrontObject.GetPageFooter("VPOPaymentEntry", False, True, 5, 1, "<div class='XXSmall Italic'>&nbsp;" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in dd/MMM/yyyy Format&nbsp;</font></div>")%>
             <input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 0px;height: 0px; visibility: hidden" type="Submit"/>
             <input id='hdSaveInvDtl' name='hdSaveInvDtl' value='' type="hidden" />
          <!-- ----------------------------------------------------------------------- -->
            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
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
