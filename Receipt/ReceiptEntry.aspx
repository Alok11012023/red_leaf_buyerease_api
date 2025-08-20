<%@ Page Language="VB" AutoEventWireup="false"  EnableEventValidation="false" CodeFile="ReceiptEntry.aspx.vb" Inherits="BuyerEaseBH.ReceiptEntry" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrReceiptEntry" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin-bottom:0;margin-right:0;margin-left:0;margin-top:0; ">
<div runat="server">
<script type ="text/jscript" language="javascript">

             function SetCaption()
                {
                    if('<%=dtHdr.Rows(0).Item("AssociateTypeID") %>'=="01")
                    {
                         document.Form1.txtCaption.value='Customer * '; 
                     }
                    else
                    {
                        document.Form1.txtCaption.value='Vendor *'; 
                    }
                }
 // =================== Fill Combo ========================================
        <%
            JSComboArray(dtWaiveReason, "WaiveReason")
        %>
              function CheckInvoiceDetails()
                  {
                    
                  var i=0;
                  if (document.Form1.chkInvoice == null ) return false;
                  if (document.Form1.chkInvoice.length == null)
                        {
                   
                            if (document.Form1.chkInvoice.checked)
                                {
                                    document.Form1.txtWaiveAmount.readOnly=false;
                                    document.Form1.cboWaiveReason.disabled=false;
                                    document.Form1.txtWaiveAmount.focus();
                                }
                          else
                                {
                                    document.Form1.txtWaiveAmount.readOnly=true;
                                    document.Form1.cboWaiveReason.disabled=true;
                                    document.Form1.txtWaiveAmount.focus();
                                }
                        }
                  else
                        {
                          for(i=0;i< document.Form1.chkInvoice.length;i++)
                            {
                         
                            if (document.Form1.chkInvoice[i].checked)
                                {
                                    document.Form1.txtWaiveAmount[i].readOnly=false;
                                    document.Form1.cboWaiveReason[i].disabled=false;
                                    document.Form1.txtWaiveAmount[i].focus();
                                }
                               else
                                {
                                    document.Form1.txtWaiveAmount[i].readOnly=true;
                                    document.Form1.cboWaiveReason[i].disabled=true;
                                   
                                }
                            }
                        }
                    }
                   
             
             function CallForm(jGenID,jRowID, jType)
			    {
    			
				    switch (jGenID) {
            		    case 'ASSO' :     // Customer or Vendor
				                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+ jType +"&AssoType=04&AssoID="+ jRowID +"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				        break;
            			case 'DNENT' :
            			            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/DebitNote/DebitNoteEntry.aspx?OptionID=301043000&pRowID="+ jRowID +"&mode=param=","_blank","toolbar=no, status=yes, scrollbars");
            				        break;
            			case 'INVENT' :     // Invoice Entry
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
                				
                	         					
				        default :
				                window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			               }
				    return;

    	        }
    	    function CallCurrencyConversion()
                {
                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Commission/CurrencyConv.aspx?OptionID=<%=strOptionID%>&AssoID=<%=dtHdr.Rows(0).Item("AssoID") %>&AssoType=<%=dtHdr.Rows(0).Item("AssociateTypeID") %>","_blank","Toolbar=no, scrollbars, width=450, height=350");
                }
          
		    //--Ankit_17_12_2008
		    function SaveDebitDetails()
                {
                var f=document.Form1 ;
		        var i, strDebitDtl='';

                if (f.chkInvoice == null) return true;
                if (f.chkInvoice.length == null )
                    {
                         strDebitDtl = f.hdDtlRowID.value+
                                '|'+f.chkInvoice.value + 
				                '|' + f.txtWaiveAmount.value +
				                '|' + f.txtRecieptAmount.value +
				                '|' + ((f.chkInvoice.checked) ? 1 : 0) +
				                '|' + f.cboWaiveReason.value +
				                '|' + f.txtRemarks[i].value;
                    
                    }
                else
                    {                    
                          for(i=0;i<f.chkInvoice.length;i++)
				                {
					                strDebitDtl = strDebitDtl  + ((strDebitDtl=='') ? "" : "~") +
					                   f.hdDtlRowID[i].value +
					                    '|' + f.chkInvoice[i].value + 
				                        '|' + f.txtWaiveAmount[i].value +
				                        '|' + f.txtRecieptAmount[i].value +
						                '|' + ((f.chkInvoice[i].checked) ? 1 : 0) +
						                '|' + f.cboWaiveReason[i].value +
						                '|' +f.txtRemarks[i].value ;
				                }
                    }
            f.HdSave.value= strDebitDtl;
                          	return true; 	
                }
		    //------------------

            function callSubmit()
	            {  
                  //if (document.Form1.cboCustomer.value == "01")
                                     
//                   if(IsBlank(document.Form1.txtAssociate.value))
//                        {
//                            alert('Associate Can not be Blank!');
//                                return false;
//                        }
                    if (document.Form1.chkInvoice != null ) 
                    {
                        if (! SaveDebitDetails()) return false;
    	            }  
	                    
	                return true;
	            } 
	        function fillWaiveReason()
	            {
	             if(document.Form1.cboWaiveReason == null ) return;
			       if(document.Form1.cboWaiveReason.length > 0 ) 
			       {
			             for(j=0;j< document.Form1.cboWaiveReason.length;j++)
			                {
			                FillCombo(document.Form1.cboWaiveReason[j], WaiveReasonArray, document.Form1.hdWaiveReasonID[j]);
			                }
			       }
			       else
			            {
                            FillCombo(document.Form1.cboWaiveReason, WaiveReasonArray, document.Form1.hdWaiveReasonID);			           
			            }
			            CheckInvoiceDetails();
			    }
            function getTotal()
                {
                }   
	            
		    function Close()
			    {
				    window.close();
			    }
			function pLoad()
			    {
			    var j;
			        SetCaption();
			        fillWaiveReason();
			       
			       if(<%=Iif(blnRefresh,1,0)%>==1) window.opener.document.Form1.btnSearchGo.click();

                    <%
	                    If Not Page.IsPostBack Then
        	                Response.Write("   jsSetWindowPosition(1440, screen.availHeight - 20, true);" & vbNewLine)
	                    End If
                    %>
			    }    
        </script>
</div>
    <form id="Form1" runat="server">
    
  
        <table cellpadding="1" cellspacing="0" width="100%" border="0">
			<tr class='GroupHead' height='26'>
				<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;Reciept Note</a></td>
				<td noWrap align="right">
					<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
				</td>
			</tr>
			<tr height='26'>
            	<td align="left" valign="top" colspan="3" class="BorderLeft BorderBottom">
            	
				<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				</td>
				<td align="right" colspan="3" class="BorderRight BorderBottom" >
                    <input type="submit" name="btnSubmit" id="btnSubmit" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72' value="Update" />
				</td>
			</tr>

			<!----- Customer & Vendor ----------------------->
			<tr>
				<td width="5%" class="BorderLeft BorderRight BorderBottom xsmall" valign="middle" nowrap>Associate&nbsp;</td>
				<td width="45%"  colspan="2" class="BorderRight BorderBottom">
				    <%
				    Response.Write("" & iif(dtHdr.Rows(0).Item("AssociateTypeID")="01","Customer","Vendor") & "")
				    %>
				</td>
				
				<td width="2%" class="BorderRight BorderBottom" valign="middle" nowrap>
				    <input type="text" class="InputNoBorder " id="txtCaption" name="txtCaption" readonly="readonly" />              
	            </td>
				<td colspan='2' width="45%"class="BorderRight BorderBottom">
	         	<% 	  
	         	    Response.Write("<a class='AncHomePage'  href='javascript:CallForm(" & Chr(34) & "ASSO" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("AssoID") & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("AssociateTypeID") & Chr(34) & ")'>")
	         	    Response.Write("" & Replace(dtHdr.Rows(0).Item("Name"), "'", "&#39;") & "")
			    %>
	         	       
				 </td>
			</tr>
			
			  <tr>
			    <!---------------------------Currency ----------------------------------------------->
			    <td width="5%" class="BorderLeft BorderRight  BorderBottom " valign="middle" nowrap>Currency &nbsp;</td>
			    <td width="30%" class="BorderRight  BorderBottom" valign="middle" nowrap>
		        <asp:DropDownList id="cboCurrency" runat="server" Height="22" Width="80%" Font-Size="X-Small" TabIndex="7"  ></asp:DropDownList>
	            </td>
	       
	            <!----------------------------Amount Recived------------------------------------------------>
	            <td width="5%" class=" BorderRight   BorderBottom"  valign="middle"  nowrap>Amount Received &nbsp;</td>
			    <td width="30%" class="BorderRight BorderBottom " valign="middle" nowrap>
			     <%Response.Write("<input type='text' name='txtAmtRecvd' id='txtAmtRecvd' value='" & Format(dtHdr.Rows(0).Item("RcptAmount"), "##0.##") & "' class='InputNoBorder ErrorMessage Bold' style='width:100%;text-align:right' readonly >")%>				    
	            </td>
	            <!----------------------------Balance------------------------------------------------->
	            <td width="5%" class=" BorderRight BorderBottom " valign="middle" nowrap>Balance&nbsp;</td>
	            <td width="25%" class="BorderRight BorderBottom ">
	    	     <%Response.Write("<input type='text' name='txtBalance' id='txtBalance' value='" & Format(dtHdr.Rows(0).Item("UnadjustedAmount"), "##0.##") & "' class='InputNoBorder ErrorMessage Bold' style='width:100%;text-align:right' readonly >")%>
	    	    </td>
			</tr>
			
			<!-----------------Receipt No & Receipt Date-------------------------->
			<tr>
			    <td width="5%" class="BorderLeft BorderRight " valign="middle" nowrap>Receipt No.&nbsp;</td>
			    <td colspan='2' width="45%"  class="BorderRight ">
			      <% Response.Write("<input type='text' class='InputNoBorder' id='txtRcptNo' name='txtRcptNo'   readonly='readonly' value='" & FrontObject.removeZeros(Trim(dtHdr.Rows(0).Item("pRowID")), 3) & "' /> ")%>
                </td>
			    <td width="5%" class=" BorderRight  " valign="middle" nowrap>Receipt Date&nbsp;</td>
				<td colspan='2' width="45%"  class="BorderRight  " align="left">
				    <% 		      				     
				        Response.Write("<input type='text' class='InputNoBorder' id='txtRcptDate' name='txtRcptDate'  onblur='checkDate(this," & intDtFormat & ",0)' style='width:90px'" & IIf(intMode > 0 , "", " readonly ") & "value='" & CommonFxn.DateCheck.DateToString(dtHDr.Rows(0).Item("RcptDt"), intDtFormat) & "'/> ")
				       if intmode > 0 then
				            Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtRcptDate','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
				       end if
				       
				     %>
		       </td>
			</tr>
			<tr>
                <td colspan='6' class='FourPX GroupBorderTop'>&nbsp;</td>
            </tr>
		</table> 
		<!--========== Invoice Details  =======================================================================-->
         <table cellspacing="0" cellpadding="1" width="100%" border="0">
		    <tr class='silver' height='22'>
			    <td colspan="13" class='BorderLeftSilver BorderTopSilver  BorderRightSilver BorderBottomWhite'>
			     <a id='Details' class='questext2 Bold SmallCaps' href='#Top'>&nbsp;Details</a></td>
			</tr>

		<%
	        Dim strAnchorString, strWaiveReasonID,strRowspan  As String
	        Dim strDebitNoteID As String
	        Dim  intLoop As Integer
	        Dim dblInvoiceAmt as Double
	        Dim  dr() as DataRow
	        intLoop = 0 :strAnchorString = ""
	        strWaiveReasonID="":strRowspan="":strDebitNoteID = "@#$%^&":dblInvoiceAmt=0
            
            
	        ' ------ Format Column Headings ----------------------------------------------
	        Response.Write("<tr height='18'>")
	        Response.Write("<td align='center' width='5%' valign='middle' colspan='2' class='silver BorderRightWhite BorderBottomWhite BorderLeftSilver Bold XXSmall'>Debit Note</td>")
	        Response.Write("<td align='center' width='5%' valign='middle' colspan='3' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Invoice</td>")
	        Response.Write("<td align='center' width='15%' valign='middle' colspan='2' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Value</td>")
	        Response.Write("<td align='center'width='30%' valign='middle' colspan='6' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>Receipt</td>")
	        Response.Write("</tr>")
	       ' Response.Write("<td align='center' width='40%' valign='middle' rowspan='2' class='silver BorderRightWhite Bold XXSmall'>Waive</td>")
	       ' Response.Write("<td align='center' width='20%' valign='middle' rowspan='2' class='silver BorderRightWhite Bold XXSmall'>Waive Reason</td>")
	       ' Response.Write("<td align='center' width='15%' valign='middle' rowspan='2' class='silver BorderRightWhite Bold XXSmall'>Remarks</td>")
	        Response.Write("<tr>")
	        '--- No------------------------------------------------
	        Response.Write("<td align='center' valign='middle' class='BorderLeftSilver silver BorderRightWhite Bold XXSmall'>No.</td>")
	        Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>No.</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Party</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>DN <br/>Amount</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Invoice<br/>Amount</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Till<br/>Date</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Now</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Balance</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Waive<br/>Of</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Waive Of<br/>Reason</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Remarks</td>")
	        Response.Write("</tr>")
	        
	        '---------------------------------------------------------------
	        
	        '--------------------Column Value--------------
	         If dtInvDtl.Rows.Count > 0 Then
	            for intLoop=0 to dtInvDtl.Rows.Count -1
	                 dr = dtInvDtl.Select("DnHdrID = '" & dtInvDtl.Rows(intLoop).Item("DnHdrID") & "'")
	             strRowSpan=iif(dr.Length  > 1 ,"rowspan='" & dr.Length & "'","")
	            
	             strAnchorString = "<a href='javascript:EditDebitNoteDtls(" & Chr(34) & dtInvDtl.Rows(intLoop).Item("DNHdrID") & Chr(34) & ")' class='AncHomePage XXSmall'>"
	            
	            Response.Write("<tr>")
	            If Trim(strDebitNoteID) <> Trim(dtInvDtl.Rows(intLoop).Item("DNHdrID")) Then
	            
	            '-- DN No.----------------------------------
                Response.Write("<td nowrap align='Left' valign='top' class='BorderLeftSilver BorderRight BorderBottom XXSmall' " & strRowSpan & ">")
	            Response.Write("<input type='checkbox' id='chkDebitNote' name='chkDebitNote' value='" & Trim(dtInvDtl.Rows(intLoop).Item("DnHDrID")) & "' onclick='getTotal(" & Chr(34) & Trim(dtInvDtl.Rows(intLoop).Item("DnHDrID")) & Chr(34) & ", this.checked)' " & IIf(intMode > 0, "", "disabled") & " " & IIf(Trim(dtInvDtl.Rows(intLoop).Item("dnRcptID")) = "", "", "checked") & ">")
		                Response.Write("<a class='questext2' href='javascript:CallForm(" & Chr(34) & "DNENT" & Chr(34) & ", " & Chr(34) & dtInvDtl.Rows(intLoop).Item("DNHdrID") & Chr(34) & ")'>")
	            Response.Write("&nbsp;" & Replace(Trim(dtInvDtl.Rows(intLoop).Item("DNNo")),"'","&#039;") & "&nbsp;</td>")
	            
	            '-- DN Date----------------------------------
	            Response.Write("<td nowrap align='Left' valign='top' class='BorderRight BorderBottom XXSmall' " & strRowSpan & ">")
		                Response.Write("<a class='questext2' href='javascript:CallForm(" & Chr(34) & "DNENT" & Chr(34) & ", " & Chr(34) & dtInvDtl.Rows(intLoop).Item("DNHdrID") & Chr(34) & ")'>")
	            Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(intLoop).Item("DNDt"), intDtFormat)  & "&nbsp;</td>")
	            end if
	            
	            '-- Invoice No--------------------------------
	            Response.Write("<td nowrap align='Left' valign='top' class='BorderRight BorderBottom XXSmall'>")
		            Response.Write("<a class='questext2' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & ", " & Chr(34) & dtInvDtl.Rows(intLoop).Item("InvHdrID") & Chr(34) & ")'>")
	            Response.Write("&nbsp;" & Replace(Trim(dtInvDtl.Rows(intLoop).Item("Invno")),"'","&#039;") & "&nbsp;</td>")
	            
	            '-- Invoice Date----------------------------------
	            Response.Write("<td nowrap align='Left' valign='top' class='BorderRight BorderBottom XXSmall'>")
		            Response.Write("<a class='questext2' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & ", " & Chr(34) & dtInvDtl.Rows(intLoop).Item("InvHdrID") & Chr(34) & ")'>")
	            Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(intLoop).Item("InvDt"), intDtFormat)  & "&nbsp;</td>")
	            
	            '-- Party Name--------------------------------------
	            Response.Write("<td  align='Left' valign='top' class='BorderRight BorderBottom XXSmall'>")
		            Response.Write("<a class='questext2' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & ", " & Chr(34) & dtInvDtl.Rows(intLoop).Item("InvHdrID") & Chr(34) & ")'>")
	            Response.Write("&nbsp;" & Replace(Trim(dtInvDtl.Rows(intLoop).Item("PartyName")),"'","&#039;") & "&nbsp;</td>")
	            
	            '-------------------DN Value--------------------------------'
                Response.Write("<td align='right' class='BorderRight BorderBottom XXSmall'>")
                Response.Write(Format(Val(dtInvDtl.Rows(intLoop).Item("DNAmount")), "##,##0.00"))
                Response.Write("&nbsp;</td>")
                
                '-------------------Invoice Value--------------------------------'
                Response.Write("<td align='right' class='BorderRight BorderBottom XXSmall'>")
                Response.Write(Format(Val(dtInvDtl.Rows(intLoop).Item("InvoiceAmount")), "##,##0.00"))
                Response.Write("&nbsp;</td>")
                
                '-------------------Receipt Till Date--------------------------------'
                Response.Write("<td align='right' class='BorderRight BorderBottom XXSmall'>")
                Response.Write(Format(Val(dtInvDtl.Rows(intLoop).Item("RcptAmount")), "##,##0.00"))
                Response.Write("&nbsp;</td>")
                
                '-------------------Receipt Now--------------------------------'
                Response.Write("<td align='right' valign='bottom' class='BorderRight BorderBottom XXSmall'>")
		            Response.Write("<input type='text' align='right' valign='top' class='InputNoBorder XXSmall' id='txtRecieptAmount' name='txtRecieptAmount' style='width:100%;' value='" & Format(Val(dtInvDtl.Rows(intLoop).Item("RcptAmount")), "##,##0.00") & "'>")
                Response.Write("&nbsp;</td>")
                
                '-------------------Receipt Balance--------------------------------'
                Response.Write("<td align='right' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("&nbsp;</td>")
                
                '-------------------WaiveAmount-------------------------------'
		            Response.Write("<td align='center'  class='BorderRight BorderBottom XXSmall'>")
		            Response.Write("<input type='checkbox' id='chkInvoice' name='chkInvoice' value='' onclick='CheckInvoiceDetails()' " & IIf(intMode > 0, "", "disabled") & " " & IIf(Trim(dtInvDtl.Rows(intLoop).Item("WaiveReasonID")) = "", "", "checked") & ">")
		            
		            Response.Write("<input type='text' class='InputNoBorder XXSmall' id='txtWaiveAmount' readonly='true' name='txtWaiveAmount' style='width:100%;' value='" & Format(Val(dtInvDtl.Rows(intLoop).Item("WaivedAmount")), "##,##0.00") & "'>")
		            Response.Write("&nbsp;</td>")

                '-------------------Waive Reason-------------------------------'
                strWaiveReasonID=""
                if  Trim(dtInvDtl.Rows(intLoop).Item("WaiveReasonID"))<> "" then  strWaiveReasonID = Trim(dtInvDtl.Rows(intLoop).Item("WaiveReasonID"))
                Response.Write("<td align='center' nowrap valign='middle' class='BorderRight BorderBottom XXSmall'>")
		            Response.Write("<select id='cboWaiveReason" & intLoop & "' name='cboWaiveReason' style='width:120 px' class='InputBorder XXSmall' onclick='SetComboValue(this.value, document.Form1.hdWaiveReasonID)' ></select>")
                Response.Write("<input type='hidden' name='hdWaiveReasonID' id='hdWaiveReasonID" & intLoop &"' value='" & strWaiveReasonID & "' />")		                
                Response.Write("</td>")
                
                '----------------------Remarks----------------------------------'
                Response.Write("<td align='left' valign='bottom' class='BorderRight BorderBottom XXSmall'>")
		            Response.Write("<input type='text'align='right' valign='top' class='InputNoBorder XXSmall' id='txtRemarks' name='txtRemarks' style='width:100%;' value='" & Replace(Trim(dtInvDtl.Rows(intLoop).Item("Remarks")), "'", "&#039;") & "'>")
		            Response.Write("&nbsp;</td>")
		            
		            Response.Write("<input type='hidden' id='hdDtlRowID' name='hdDtlRowID' value='" & Trim(dtInvDtl.Rows(intLoop).Item("dnRcptID")) & "'/>")
                
	            Response.Write("</tr>")
	             strDebitNoteID = Trim(dtInvDtl.Rows(intLoop).Item("DNHdrID"))
	            next
	         end if
	        
	    %>
	  <!---------------------------To give Blank Space--------------------------------------->
			 <tr><td class='NinePX' colspan='10'>&nbsp;</td></tr>
	  <!--------------------------- Remarks --------------------------------->
			<tr class='silver' height="22">
			    <td class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver' colspan='10'>
			    <a id='Remarks' class='questext2 Bold SmallCaps' href='#Top'>&nbsp;Remarks</a></td>
		    </tr>
			<tr>
			<td colspan="10" class="BorderLeftSilver BorderRightSilver BorderBottomSilver" width="100%" valign="Top">
			<%
			    Response.Write("<textarea id='txtRemarks' name='txtRemarks'  rows='5' class='inputNoBorder questions' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("RcptRemarks"), "'", "&#039;") & "</textarea>")
            %>					
			</td>
			</tr>
			</table>         	              
			<!--===============================================================================================-->
		
			<table cellpadding="0" cellspacing="0" width="100%" border="0">
			<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>
			<tr>
				<td class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
				<td class="BorderPageBottom silver XXSmall Italic" align="right">
					<%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
				</td>
			</tr>
		</table>		
    	              
			<!--===============================================================================================-->
		   <input type ="hidden" id="hdHdrRowID" name="hdHdrRowID" value='<%= strpRowID %>' />
           <input type="hidden" id="HdSave" name="HdSave" value='' />
    </form>
</body>
</html>
