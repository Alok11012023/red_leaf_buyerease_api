<%@ Page Language="VB" AutoEventWireup="false"  EnableEventValidation="false" CodeFile="CreditNotePaymentEntry.aspx.vb" Inherits="BuyerEaseBH.CreditNotePaymentEntry" %>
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
function OpenReport(jRptType, jRowID, jOpenMode)
        {
            switch (jOpenMode) {
                case 3:         // Column Picker
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&OpenMode=1&rptType="+jRptType+""); //,"_blank","toolbars=no, status=yes, scrollbars=yes");
                        break;
                case 2:         // Report Entry
		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/FieldPicker.aspx?OptionID=<%=strOptionID%>&RepID="+jRptType+"&SearchID=&SearchText=&setDefValue=&SetText=&MoreCriteria=&GoToWithID="+jRowID+""); //,"_blank","toolbars=no, status=yes, scrollbars=yes");
                        break;
                case 1:         // Report Entry
                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&rptType="+jRptType+"");
                        break;                
                default:            // case 0: Report Viewer
                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jRptType+"");
                        break;
            }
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
        <script  type ="text/javascript" language="javascript">
            function ACN_AfterHeader(pRowID, OPtionID, AssoID, CompanyID) {
                     if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnSearchGo != null)
                       window.opener.document.Form1.btnSearchGo.click();
                   parent.location = 'CreditNotePaymentEntry.aspx?OptionID=' + OPtionID + '&Mode=1&pRowID=' + pRowID + '&AssoID=' + AssoID + '&CompanyID=' + CompanyID + '';
                     return;
                    }


       	//-------------------------------------------------------------------------------//
        function CallForm(jGenID,jRowID, jType, jType2)
	        {
		        switch (jGenID) 
                {
		            case 'ASSO' :     // Customer or Vendor
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+ jType +"&AssoType=04&AssoID="+ jRowID +"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    				        break;
    		        case 'BPO':
				            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId="+jType+"&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
				            break;	           	
    		        case 'POI':
				            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID="+jType2+"&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
				            break;	           	
    		        case 'INVENT' :     // Invoice Entry
    				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=");  //,"_blank","toolbar=no, status=yes, scrollbars");
    				        break;				
		            case 'AWB':
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselAWBEntry.aspx?OptionID=301034000&HdrID="+jRowID+"&pRowID="+jType+"");
				            break;
		            case 'VESSEL':
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselEntry.aspx?OptionID=301034000&pRowID="+jRowID+"&EntryMode=1");
				            break;
	                case 'COM':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=2&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");                            
    				        break;
    		        case 'ENCL':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
    				        break;	
//    				case 'DNSHEET':       //  Generate DN Crystal Report
//    		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jGenID+"");
//    				        break;			
            		case 'CLMNAV' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimNav.aspx?OptionID=301042000&SelectDNDtlID="+jRowID+"&Mode=2&Param=");
            				break;
            		case 'CLM' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Claims/ClaimEntry.aspx?OptionID=301042000&pRowID="+jRowID+"&AddDNDtlID="+jType+"&Mode=2&Param=");
            				break;
            		case 'REPORT':
			                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtToHtml.aspx?ParamInfo="+jRowID+"&OptionID="+jType2+"&setDefValue="+jType+"|&SetText=&SearchID=hdParam&SearchText=hdParamText&SearchGo=") ;
            				break;
    			    default:     // Invoice Entry
    				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
			    }
     	    	return;       
            }
           function PrintDocs(jrptType,jRowID,jModule,jMode)
           {
	       if(jMode > 0)
            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&module="+jModule+"&rptType="+jrptType+"");
	       else
    	     window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jrptType+"");
           }

        </script>
</div>
    <form id="Form1"  method="post" runat="server" >
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
        <table cellpadding="2" cellspacing="0" width="100%" border="0">
			<tr class='GroupHead' height='26'>
				<td nowrap align="left" colspan="6"><a id="Top" class='GroupHead'>&nbsp;Agent Commission Payment</a></td>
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
                    <input type="submit" id="btnApprove" name="btnApprove" value="Approve" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
                    <input type="submit" id="btnPageReload" name="btnPageReload" value="Refresh" runat="server" style="display: none; width: 0; height: 0" />

				</td>
				
                <td colspan="5" align="right" class="BorderBottom" nowrap>
                     <div style=" text-align:right; width:auto; display: inline-block;">
                    <cc1:C1Menu ID="C1MenuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                        ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                        VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />  </div>
                </td>
			</tr>

			<!----- Row 1 ----------------------->
            <tr height='26'>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Company&nbsp;</td>
				<td colspan="1" width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				   <%
				       Response.Write("<input id='hdCompanyID' name='hdCompanyID' type='hidden' value='" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "' readonly class='InputNoBorder' style='width:100%'   />")
				       Response.Write("<a class='questions' href='#'>" & Trim(dtHdr.Rows(0).Item("CompanyDS").ToString) & "</a>&nbsp;")
                       %>

				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Payment No.&nbsp;</td>
				<td width="28%" colspan="2" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
			            Response.Write("<input type='text' id='txtPaymentNo' name='txtPaymentNo' maxlength='50' value='" & Replace(dtHdr.Rows(0).Item("CNNo"),"'","&#39;") & "' " & IIf(intMode < 1 And CommonFxn.CodeGenerationLogic.IsFeedable("83"),"","readonly") & " class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='5' />")
				    %>
				</td>
                <td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Tranx Date&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">
				    <%
				        Response.Write(FrontObject.GetC1DateTextHTML("txtCNDt", "hdCNDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CNDt")), , intMode < 1, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
				    %>
				</td>
			</tr>

			<!----- Row 2----------------------->
			<tr height='26'>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Agent&nbsp;</td>
				<td colspan="1" width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
				        Response.Write("<a class='questions' href='#'>" & Trim(dtHdr.Rows(0).Item("ASSODS").ToString)& "</a>&nbsp;")
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Ref. No.&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				      <%
				          Response.Write("<input type='text' id='txtDNRefNo' name='txtDNRefNo' maxlength='50' value='" & Replace(dtHdr.Rows(0).Item("AgentRefNo"), "'", "&#39;") & "'  class='InputNoBorder questext2 Bold' maxlength='50' style='width:100%' TabIndex='4' " & IIf(Val(IsReadOnly) < 1, "", "readonly") & " />")
				    %>
				  
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Ref. Date&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">
				      <%
				          Response.Write(FrontObject.GetC1DateTextHTML("txtRefDt", "hdRefDt", IIf(intMode > 0, CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AgentRefDt")), ""), , Val(IsReadOnly) < 1, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
				    %>
				</td>
			</tr>

			<!----- Row 3 ----------------------->
			<tr height='26'>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Currency&nbsp;</td>
				<td colspan="1" width="38%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				       <asp:DropDownList ID="cboCurrency" runat="server" Height="22" Width="100%" CssClass="questext2" onchange='SetCurrConvCaption()'
                     TabIndex="4">
                </asp:DropDownList>
                <%
                    If Not cboCurrency.Visible And cboCurrency.Items.Count > 0 Then
                        Response.Write("" & cboCurrency.SelectedItem.Text & "&nbsp;")
                    End If
                %>
             
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Commission Amount&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderRight BorderBottom questext2">
				    <%
				        Response.Write("<input type='text' id='txtCNAmount' name='txtCNAmount' maxlength='50' value='" & Math.Round(dtHdr.Rows(0).Item("CommissionAmt"), 2) & "' class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='4' readonly onchange='SetTotalValue();' />")
				    %>
				</td>
				<td nowrap width="2%" align="left" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;Status&nbsp;</td>
				<td colspan="2" width="28%" align="left" valign="middle" class="BorderBottom questext2 Bold">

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

		
			
			<tr>
                <td colspan='7' class='FourPX BorderTopSilver'>&nbsp;</td>
            </tr>
		</table> 

		<!--========== Invoice Details  =======================================================================-->
	    <%
	        DisplayCNDetailPart()
	        'If intMode > 0 And strpRowID <> "" Then DisplayHTMLTaxesCal(strTaxesCalculation)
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
                        Response.Write("<textarea id='txtDNRemarks' name='txtDNRemarks'  rows='5' class='inputNoBorder questext2' style='width:100%' " & IIf(intMode > 0 , " onblur='javascript:CheckTextAreaLength(this,2000)' ", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("CNRemarks"), "'", "&#039;") & "</textarea>")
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
