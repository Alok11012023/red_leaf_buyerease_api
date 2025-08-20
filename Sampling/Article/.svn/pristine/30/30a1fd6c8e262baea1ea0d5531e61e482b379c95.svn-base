<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ArticleEntry" CodeFile="ArticleEntry.aspx.vb"  %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server" >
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

function PrintDocs(jrptType,jRowID,jModule,jMode)
{
	    if(jMode > 0)
        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&module="+jModule+"&rptType="+jrptType+"");
	    else
    	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jrptType+"");
}

   </script>
    </div>
	<form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
		
        <table cellpadding="0" cellspacing="0" width="100%" border="0">
         <!--==================================Top Header=============================================================-->
         <%  FrontObject.GetPageHeader("POMaterialAllocationEntry", False, False, 5, 1, strDescr, "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
				
        <!--==================================Top Header=============================================================-->

        <!--==================================Button Header=============================================================-->
        <tr height='26'>
                    <td align="right" colspan='3' valign="top"  class="BorderLeft BorderBottom">&nbsp;
                    <input type="submit" name="btnRefresh" id="btnRefresh" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192'/>
                 
                    <input type="submit" name="btnUpdate" id="btnUpdate" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="submit" name="btnReady" id="btnReady" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192'  />
                    <input type="submit" name="btnHold" id="btnHold" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192'  />
                    <input type="button" name="btnCancel" id="btnCancel" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="submit" name="btnCancelSet" id="btnCancelSet" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="submit" name="btnClose" id="btnClose" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="submit" name="btnApprove" id="btnApprove" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="submit" name="btnDelete" id="btnDelete" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />
                    <input type="button" name="btnRework" id="btnRework" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192' />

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
         <tr style='height:28px;'>
          <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2"  valign="middle">
          &nbsp;<%= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~02"))%>&nbsp;

          </td>
          <td  width="35%"  class="BorderRight BorderBottom questext2" valign="middle">
       
                <asp:dropdownlist id="cboAssociateType" runat="server" Height="22" Width="85%" Font-Size="X-Small" TabIndex="11" onchange='javascript:AssociateOnChange()' >
                <asp:ListItem Value="01">Customer</asp:ListItem>
                <asp:ListItem Value="02">Vendor</asp:ListItem>
                </asp:dropdownlist>
       

          </td>
           <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
          
             &nbsp;<span id='spnAssoTypeHeading' name='spnAssoTypeHeading'>Customer</span>&nbsp;
           </td>
            <td width="35%" class="BorderRight BorderBottom" >
            <%
                Response.Write("<input type='button' name='btnAssoSelected' id='btnAssoSelected' " _
                              & " onclick='AssoHeaderSelected()' style='width:0px;height:0px;visibility:hidden;' />")
                Response.Write(" <input type='text' value='"& sAssociateDS &"' id='txtAssoTypeDS' name='txtAssoTypeDS'  style='width:80%;'  class='InputNoBorder'  readonly />")
                Response.Write("<input type='hidden' value='" & sAssociateID & "' id='hdAssoTypeID' name='hdAssoTypeID' />")
                If iReadonlyMode < 1 Then Response.Write(" <img style='cursor: pointer' onclick='AssociateOpenHelp()' alt='Associate' src='../../sysImages/file.gif' name='imgHelp' TabIndex='78'  />")
             %>
          
          
            </td>

            <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;<% Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~20")))%>&nbsp;
           </td>
            <td width="35%" class="BorderRight BorderBottom">
             <%
                 Response.Write(FrontObject.GetC1DateTextHTML("txtArticleDate", "hdArticleDate", sTranxDate, ,iReadonlyMode<1, False))
              %>
            </td>
         </tr>
         <!--==================================PO No,Po Temp No,Receipt Date End=============================================================-->

         <!--==================================Customer,Buyer,Issue Date Start=======================================================-->

         <tr style='height:26px;'>
          <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
            &nbsp;<a href="javascript:CallForm('COLIST')" id="aCompany" class="questions">Company</a>&nbsp;
        
          </td>
          <td  width="35%" class="BorderRight BorderBottom" valign="middle">

          
                <%
            Response.Write("<input id='hdCompanyID' name='hdCompanyID' type='hidden' value='" & sCompanyID & "' readonly class='InputNoBorder' style='width:100%'   />")
            %>
         <asp:dropdownlist id="cboCompany" runat="server" Height="22" Width="85%" Font-Size="X-Small" TabIndex="11" onchange='ReceiveOnChange()'></asp:dropdownlist>&nbsp;
            <%
				            If Not cboCompany.Visible And cboCompany.Items.Count > 0 Then
				                Response.Write("&nbsp;")
				                If Trim(sCompanyID) <> "" Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>")
				                Response.Write("" & cboCompany.SelectedItem.Text & "</a>&nbsp;")
			                ElseIf Not cboCompany.Visible Then
			                    Response.Write("&nbsp;")
                End If
                
				        %>	


          
          </td>
           <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
           &nbsp;<span id='spnAssoContactHeading' name='spnAssoContactHeading'>Buyer</span>&nbsp;
           </td>
            <td width="35%" class="BorderRight BorderBottom questions" >
             
             
            
          <%
              Response.Write("<select id='cboAssocontact' name='cboAssocontact' onchange='javascript:OnAssocontactChange()' style='width:85%; font-size:x-small; height:22px;' " & IIf(iReadonlyMode > 0, "disabled", "") & " >")
              Response.Write(" </select>")
              Response.Write("<input type='hidden' value='"& sAssoContactID &"' id='hdAssoTypeContactID' name='hdAssoTypeContactID' />")
           %>
               
            </td>
             <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">&nbsp;<%= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strMainID & "~" & strMainID))%>&nbsp;</td>
            <td width="35%" class="BorderRight BorderBottom questions">
             <%
                 
                 Response.Write("<input type='text' id='txtIIArticleNo' name='txtIIArticleNo' class='InputNoBorder questext2 Bold' " & IIf(iReadonlyMode < 1 And CommonFxn.CodeGenerationLogic.IsFeedable(strMainID), "", "readonly") & " value='" & Replace(sArticalNo, "'", "&#39;") & "' style='width: 150px' TabIndex='2' " & IIf(iReadonlyMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable(strMainID), "Placeholder='Enter " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strMainID & "~" & strMainID)) & "'", "") & "/>")
             
              %>
            
            </td>
         </tr>

         <!--==================================Customer,Buyer,Issue Date End=========================================================-->

         <!--==================================Customer,Vendor,Buyer Start=======================================================-->

         <tr style='height:30px;'>
          <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
          &nbsp;<% Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~03")))%>&nbsp;
          </td>
          <td  width="35%"  class="BorderRight BorderBottom questext2" valign="middle" >
          <asp:dropdownlist id="cboPurpose" runat="server" Height="22" Width="85%" Font-Size="X-Small" TabIndex="11" onchange='ReceiveOnChange()' >
                <asp:ListItem Value="G">General</asp:ListItem>
                <asp:ListItem Value="D">Development</asp:ListItem>
                </asp:dropdownlist>&nbsp;
          </td>
           <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;<%= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~31"))%>&nbsp;
           </td>
            <td width="35%" class="BorderRight BorderBottom questext2" >
            <%
                If iPageType > 0 Then
                    Response.Write("<input type='button' name='btnIssueSelected' id='btnIssueSelected' " _
                              & " onclick='ArticleIssueHelpSelected()' style='width:0px;height:0px;visibility:hidden;' />")
                    Response.Write(" <input type='text' value='" & sArticleIssueDS & "' id='txtIssueDS' name='txtIssueDS'  style='width:80%;'  class='InputNoBorder'  readonly />")
                    Response.Write("<input type='hidden' value='" & sArticleIssueID & "' id='hdIssueID' name='hdIssueID' />")
                    If iReadonlyMode < 1 Then Response.Write(" <img style='cursor: pointer' onclick='IssueArticleRef()' alt='Associate' src='../../sysImages/file.gif' name='imgHelp' TabIndex='78'  />")
                Else
                    Response.Write(" <input type='checkbox' id='IsReturnable' name='IsReturnable' " & IIf(iReturnable > 0, "checked", "") & " onclick='javascript:OnIsReturnableChange(this);' " & IIf(iReadonlyMode < 1, "", "disabled") & " />")
                    Response.Write("<input id='hdIsReturnable' name='hdIsReturnable' type='hidden' value='" & iReturnable & "'  />")
                End If
             
             %>
         
            </td>
             <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
             <%
               If intMode > 0 Then
                   Response.Write("&nbsp;Article Status&nbsp;")
               End If
               %>
           </td>
            <td width="35%" class="BorderRight BorderBottom questext2" >
             <%
                 If intMode > 0 Then
                     Dim strValue, strToolTip As String
                     strValue = FrontObject.CommonStatus(Val(sStatus), BuyerEaseBH.FrontCommon.StatusType.Caption)
                     strToolTip = ""
                     If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                         strToolTip = IIf(sStatus = "50" And Trim(sCancelReason) <> "", "title='header=[Cancelled] body=[" & Replace(sCancelReason, "'", "&#039;") & "]'", "")
                     End If
                     Response.Write("&nbsp;<span class='Bold'>" & FrontObject.removeZeros(strpRowID, 3) & "</span>")
                     Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strValue & "</sup></span>")

                     Response.Write("<br />&nbsp;<span class=NinePX'>-&nbsp;created on:&nbsp;" & srecAddDT & "</span>")
                     
                    
                 End If
              %>
            </td>
         </tr>

         <!--==================================Customer,Vendor,Buyer End=======================================================-->

         <!--==================================NameOfRep Start=======================================================-->
         <tr style='height:30px;'>
         <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">
           &nbsp;<% Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~26")))%>&nbsp;
         </td>
           
           <td  width="35%"  class="BorderRight BorderBottom questext2" valign="middle" >
             <%
                 Response.Write("  <input type='text' value='" & Trim(sNameOfRep) & "' id='TxtNameOfRep' name='TxtNameOfRep' " & IIf(iReadonlyMode = 1, "readonly", "") & " />")
               %>
           </td>
           <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">
         
         
           </td>
            <td width="35%" class="BorderRight BorderBottom questext2" > </td>
           <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle"></td>
            <td width="35%" class="BorderRight BorderBottom questext2" > </td>

          </tr>
         <!--==================================NameOfRep End=======================================================-->

         <!--Detial Part Start-->
         <tr><td colspan='6'>
         <br /><br />
            <%
             DisplayHTML()
             %>
         </td></tr>
         <!--Detial Part End--> 
          

           <tr><td colspan='6'>
           <br /><br />
            <%
                DisplayRemarks()
             %>
         </td></tr>

          <tr><td class='NinePX' colspan='6'>&nbsp;<br /></td></tr>



        

             <%  FrontObject.GetPageFooter("", False, False, 5, 1, "<div class='XXSmall Italic'>&nbsp;" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in dd/MMM/yyyy Format&nbsp;</font></div>")%>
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
