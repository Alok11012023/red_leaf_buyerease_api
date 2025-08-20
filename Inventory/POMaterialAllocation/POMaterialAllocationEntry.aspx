<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POMaterialAllocationEntry" CodeFile="POMaterialAllocationEntry.aspx.vb" %>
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
    <div runat ="server" >
     <script type="text/javascript" language="javascript">
         function ShowCSTree(jCSID, jCSType, jCSReverse) {
            ShowTree(jCSID, jCSReverse);

            objEx =  GetObjectByID('ex' +jCSID);
            if(objEx == null ) return;
        }

        	function CancelAllocation(sButton)
			{
                jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=345&OptionID=<%=strOptionID%>&CancelID=&CancelDs=&ReturnField=hdCancelReason&PostActionButton='+ sButton +'', 'Specify Cancellation Reason...', 1, false, false, 360, 250);
                return;
                
             }
     function pLoad()
			{
				if(<%=Iif(blnRefresh,1,0)%>==1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnRefresh != null) 
				    window.opener.document.Form1.btnRefresh.click();
				
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
						
				if(<%=intCloseMe%>==1)	window.close();

                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(940, screen.availHeight - 20, true);" & vbNewLine)
	                End If
                %>
			}
       
       function Close()
			{
				window.close();
			}

   </script>
    </div>
	<form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
		
        <table cellpadding="0" cellspacing="0" width="100%" border="0">
         <!--==================================Top Header=============================================================-->
				<tr class='GroupHead' height='26'>
					<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;<%= strDescr%></a></td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
					</td>
				</tr>
        <!--==================================Top Header=============================================================-->

        <!--==================================Button Header=============================================================-->
        <tr height='26'>
                    <td align="right" colspan='3' valign="top"  class="BorderLeft BorderBottom">&nbsp;
                    <input type="submit" name="btnRefresh" id="btnRefresh" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192'/>
                    <input type="submit" name="btnAddNew" id="btnAddNew" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' onclick='return SaveValidation();'/>
                    <input type="submit" name="btnUpdate" id="btnUpdate" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' onclick='return UpdateValidation(0);'/>
                    <input type="submit" name="btnReady" id="btnReady" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' onclick='return UpdateValidation(1);' />
                    <input type="submit" name="btnHold" id="btnHold" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="button" name="btnCancel" id="btnCancel" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="submit" name="btnCancelSet" id="btnCancelSet" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="submit" name="btnClose" id="btnClose" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    
                    <input type="submit" name="btnApprove" id="btnApprove" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />

                    <input type="submit" name="btnReleaseAndDeallocate" id="btnReleaseAndDeallocate" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="hidden" name="hdReleaseAndDeallocate" id="hdReleaseAndDeallocate" value="" runat="server" />
   
                    <input type="submit" name="btnDelete" id="btnDelete" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="button" name="btnRework" id="btnRework" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    
                    <input type="submit" name="btnAddMRP" id="btnAddMRP" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />

                    </td>
                  <td colspan='3' align="right" class="BorderBottom BorderRight">
                    <div style=" text-align:right; width:auto; display: inline-block;">
                        <cc1:C1Menu ID="mnuPOOptions" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                            ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
                            </div>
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

         <!--==================================PO No,Po Temp No,Receipt Date Start=============================================================-->
         <tr style='height:26px;'>
          <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
          &nbsp;PO No.&nbsp;<span style="color:Red;">*</span>&nbsp;
          </td>
          <td  width="35%"  class="BorderRight BorderBottom questext2" valign="middle">
          <input type='hidden' value='<%=sPO_RowID %>' id='hdPOID' name='hdPOID' />
           <input type='hidden' value='<%=sCompanyID %>' id='hdCompanyID' name='hdCompanyID' />
            <input type='text' value='<%=sPO_Number %>' id='txtPOName' name='txtPOName'  style='width:80%;'  class='InputNoBorder'  readonly />
               <input type='button'  id='btnPOSelected' name='btnPOSelected'  style='width:0px;height:0px;visibility:hidden;' onclick='PO_HelpSelected()' />
          <%
              If (intMode < 1) Then Response.Write("<img style='cursor: pointer' onclick='POOpenHelp()' alt='Delivery Place' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='0' title='Select PO' />")
           %>
          </td>
           <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;PO Temp No
           </td>
            <td width="35%" class="BorderRight BorderBottom" id='POTempNo_TD' name='POTempNo_TD'>
            <%= sPO_TempNo%>
            </td>
             <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;Receipt Date
           </td>
            <td width="35%" class="BorderRight BorderBottom">
             <%
                 Response.Write(FrontObject.GetC1DateTextHTML("txtReciptDate", "hdReciptDate", sPO_RDate, , False, False))
              %>
            </td>
         </tr>
         <!--==================================PO No,Po Temp No,Receipt Date End=============================================================-->

         <!--==================================Company,Buyer Po No,Buyer PO Date Start=======================================================-->

         <tr style='height:26px;'>
          <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
          &nbsp;Company&nbsp;
          </td>
          <td  width="35%" class="BorderRight BorderBottom" valign="middle" id='Company_TD' name='Company_TD'>
           <%= sPO_Company%>
          </td>
           <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;Buyer PO No.
           </td>
            <td width="35%" class="BorderRight BorderBottom" id='BuyerPO_TD' name='BuyerPO_TD'>
               <%= sPO_BuyerNo%>
            </td>
             <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;Buyer PO Date</td>
            <td width="35%" class="BorderRight BorderBottom">
             <%
                 Response.Write(FrontObject.GetC1DateTextHTML("txtBuyerPODate", "hdBuyerPODate", sPO_BuyerDate, , False, True))
              %>
            
            </td>
         </tr>

         <!--==================================Company,Buyer Po No,Buyer PO Date End=======================================================-->

         <!--==================================Customer,Vendor,Buyer Start=======================================================-->

         <tr style='height:26px;'>
          <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
          &nbsp;Customer&nbsp;
          </td>
          <td  width="35%"  class="BorderRight BorderBottom questext2" valign="middle" id='Customer_TD' name='Customer_TD'>
         <%= sPO_Customer%>
          </td>
           <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;Vendor
           </td>
            <td width="35%" class="BorderRight BorderBottom" id='Vendor_TD' name='Vendor_TD'>
           <%= sPO_Vendor%>
            </td>
             <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;Buyer
           </td>
            <td width="35%" class="BorderRight BorderBottom"  id='Buyer_TD' name='Buyer_TD'>
             <%= sPO_Buyer%>
            </td>
         </tr>

         <!--==================================Customer,Vendor,Buyer End=======================================================-->


         <!--==================================Division,MR,LR Start=======================================================-->
         <tr style='height:26px;'>
          <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
          &nbsp;Division
          </td>
          <td  width="35%"  class="BorderRight BorderBottom questext2" valign="middle" id='Division_TD' name='Division_TD'>
       <%= sPO_Division%>
          </td>
           <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;MR
           </td>
            <td width="35%" class="BorderRight BorderBottom" id='MR_TD' name='MR_TD'>
             <%= sPO_MR%>
            </td>
             <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;LR
           </td>
            <td width="35%" class="BorderRight BorderBottom" id='LR_TD' name='LR_TD'>
             <%= sPO_LR%>
            </td>
         </tr>
         <!--==================================Division,MR,LR End=======================================================-->

         <!--==================================Allocation No,Date Start=======================================================-->

         <tr style='height:26px;'>
          <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
      &nbsp;Allocation Temp No.
          </td>
          <td  width="35%"  class="BorderRight BorderBottom questext2" valign="middle">
      
            <input type='text' value='<%=sAllocation_No %>' id='txtAllocationNo' name='txtAllocationNo'  style='width:80%;'  class='InputNoBorder' placeholder='Allocation No' />
        
          </td>
         
             <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
                &nbsp;Allocation Date&nbsp;<span style="color:Red;">*</span>&nbsp;
           </td>
            <td width="35%" class="BorderRight BorderBottom">
             <%
                 Response.Write(FrontObject.GetC1DateTextHTML("txtAllocationDate", "hdAllocationDate", sAllocation_Date, , True, True))
              %>
            </td>

           <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
           <%
               If intMode > 0 Then
                   Response.Write("&nbsp;Allocation Status&nbsp;")
               End If
               %>
           </td>
            <td width="35%" class="BorderRight BorderBottom">
             <%
                 If intMode > 0 Then
                     Dim strValue, strToolTip As String
                     strValue = FrontObject.CommonStatus(Val(sAllocation_Status), BuyerEaseBH.FrontCommon.StatusType.Caption)
                     strToolTip = ""
                     If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                         strToolTip = IIf(sAllocation_Status = "50" And Trim(sAllocationCancelMsg) <> "", "title='header=[Cancelled] body=[" & Replace(sAllocationCancelMsg, "'", "&#039;") & "]'", "")
                     End If
                     Response.Write("&nbsp;<span class='Bold'>" & FrontObject.removeZeros(strHdr_pRowID, 3) & "</span>")
                     Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strValue & "</sup></span>")

                     Response.Write("<br />&nbsp;<span class=NinePX'>-&nbsp;created on:&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("recAddDT")) & "</span>")
                     
                    
                 End If
              %>
            </td>

         </tr>

       
         <!--==================================Allocation No,Date End=======================================================-->

         <tr style='height:26px;'>
           <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
      &nbsp;Store
          </td>
          <td  width="35%"  class="BorderRight BorderBottom questext2" valign="middle">
      <input type='hidden' id='hdAllocationPlaceID' name='hdAllocationPlaceID' value='<%=sStoreID %>' />
            <input type='text' value='<%=sStoreName %>' id='txtAllocationPlace' name='txtAllocationPlace'  style='width:80%;'  class='InputNoBorder' placeholder='Allocation Place' readonly />
        <img style='cursor: pointer' onclick='jsOpenHelp("793","txtAllocationPlace", "hdAllocationPlaceID")' alt='Allocation Place' src='../../sysImages/file.gif' name='imgHelp' TabIndex='78'  />
          </td>
         </tr>

         <!--Detial Part Start-->
         <tr><td colspan='6'>
         <br /><br />
         <%
             DisplayHTML()
             %>
         </td></tr>
         <!--Detial Part End--> 
          
          <tr><td class='NinePX' colspan='6'>&nbsp;<br /></td></tr>



           <tr><td colspan='6'>
          <table cellpadding="0" cellspacing="0" width="100%" border="0">
				<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>
				<tr>
					<td class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<td class="BorderPageBottom silver XXSmall Italic" align=right>
						<%Response.Write("All dates are in dd/MMM/yyyy Format&nbsp;</font> ")%>
					</td>
				</tr>
			</table>
            </td></tr>
        </table>


         <input type="hidden" id="hdCancelReason" name="hdCancelReason" value="" />
          <!-- ----------------------------------------------------------------------- -->
            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>
               
		    <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl1" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
                <ContentTemplate>
                <table id='Tbl_Help' name='Tbl_Help' border='0' cellpadding='0' cellspacing='0' width='100%'>
                
                </table>
              <input type='hidden' id='hdRowNo' name='hdRowNo'  value=''/>
              <input type='hidden' id='hdMatType' name='hdMatType'  value=''/>
                </ContentTemplate>
            </cw1:C1Window>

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
                <ContentTemplate>
              
                </ContentTemplate>
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->

        </form>
	</body>
</html>
