<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MonthlyExpencesNav" CodeFile="MonthlyExpencesNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">

<head id="hdrDebitNoteNav" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>

	<body onload="pload()" style="margin:0 0 0 0">
    <div runat="server">
		<script type ="text/javascript" language="javascript">
//		    function vari() {alert(1);}

//	   function AddCommission(jMode,pRowID)
//			{
//			    var strsearch;
//		        strsearch='';
//			    window.open("../helps/HelpForm.aspx?HelpNo=661&IdField=hdAssoID&TextField=txtAssoName&TextAlso=T&SearchOn="+strsearch,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
//		
//			}
//       function CallEntry() {
//           alert(1);
//                if (IsBlank(GetObjectByID('txtInvNO').value)) return;
//                GetObjectByID('txtInvNO').value = '';
//                alert(GetObjectByID('hdInvID').value);
//                var strTempStr = GetObjectByID('hdInvID').value.split("|");
//                
//                if (strTempStr.length > 1)
//                    
//                   // CallForm( 'DBN', '', strTempStr[0], strTempStr[1],strTempStr[2]); 
//                //window.open("DebitNoteEntry.aspx?OptionID=<%=strOptionID%>&intmode=1&pRowID=&AssoType="+ strTempStr[0] +"&AssoID="+ strTempStr[1] +"","_blank","toolbar=no, status=yes, scrollbars"); 
//                return;
//            }
//            
//    	function CallForm(jGenID, jRowID, jType, jType2,jType3)
//			{
//				switch (jGenID) {
//            		case 'INVENT' :     // Invoice Entry
//            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=1&Param=");  //,"_blank","toolbar=no, status=yes, scrollbars");
//            				break;				
//            		case 'DBN' :    
//            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/DebitNote/DebitNoteEntry.aspx?OptionId=<%=strOptionID%>&pRowID="+jRowID+"&AssoType="+jType+"&AssoID="+jType2+"&CompanyID="+jType3+"&Mode=&Param=");  //,"_blank","toolbar=no, status=yes, scrollbars");
//                			break;
//		            case 'AWB':
//		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselAWBEntry.aspx?OptionID=301034000&HdrID="+jRowID+"&pRowID="+jType+"");
//				            break;
//		            case 'VESSEL':
//		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/VesselEntry.aspx?OptionID=301034000&pRowID="+jRowID+"&EntryMode=1");
//				            break;
//			        case 'COM':
//                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=2&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");                            
//            				break;
//            		case 'ENCL':
//                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
//            				break;		
//            		case 'LIST':
//			                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo="+jRowID+"&OptionID="+jType+"&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=") ;
//			                break;
//                	default:
//                	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID="+jRowID+"&Mode=2&Param=","_blank","toolbar=no, status=yes, scrollbars");
//			           }
//				return;
//    	    }

//		function Home()
//			{
//				parent.location="<%=CommonFxn.GMainPage%>";
//			}
		    function OpenGenHelp(jpGenRowID, jMode, IsAgent) {
		        var sParam;
		        if (IsAgent == '0') {
		            if (jMode == 0) {
		                sParam = "GenID=585&MainID=&GenTypeID=05&OptionID=301085000&Privilege=3&CommunityID=&mode=1";
		            }
		            else {
		                sParam = "GenID=585&MainID=&pRowID=" + jpGenRowID + "&GenTypeID=05&OptionID=301085000&Privilege=3&CommunityID=&mode=0";
		            }
		        } else {
		            if (jMode == 0) {
		                sParam = "GenID=586&MainID=&GenTypeID=05&OptionID=301085000&Privilege=3&CommunityID=&mode=1";
		            }
		            else {
		                sParam = "GenID=586&MainID=&pRowID=" + jpGenRowID + "&GenTypeID=05&OptionID=301085000&Privilege=3&CommunityID=&mode=0";
		            }
                }

		        OpenFormParamEx(jRootPath + '/Master/General/GenDetail.aspx', sParam, "_blank", "toolbar=no, status=yes, scrollbars=yes, left=200, width=500, height=500", 0);
		    }
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		    <table cellspacing ="0" cellpadding="0" width="100%" border="0">
			    <tr class="GroupHead" style="height:24px">
				    <td colspan="2">&nbsp;Monthly Expenses&nbsp;</td>
				    <td nowrap align="right">&nbsp;</td>
			    </tr>
			    <tr style="height:24px">
               
				    <td noWrap align="left" class="questext2">
					    &nbsp;Search
					    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
					    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px"  type="button" value="Go" name="btnSearchGo" runat="server" />
                        <input id="buttLookup" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px; visibility:hidden"  type="button" value="Go" name="buttLookup" runat="server" />
					     <%
					         strValue = "jsOpenReport(" & Chr(34) & "VPODN01" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                                & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                                & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					         ' Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					           ' & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & strValue & "' />")
                         %>
                         <asp:DropDownList ID="cboExpenseype" AutoPostBack="True" runat="server" Font-Size="X-Small"
                           Font-Bold="true" Width="140px" Height="22">
                           <asp:ListItem Value="0" Text="All"></asp:ListItem>
                           <asp:ListItem Value="1" Text="Agent"></asp:ListItem>
                           <asp:ListItem Value="2" Text="Company"></asp:ListItem>
                          </asp:DropDownList>
				    </td>
				   <td noWrap align="left" class="questext2">
                         <%
					         Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                             Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                             If intTotalPages > 1 And intSelectedPage > 0 Then
                                 Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                             End If
                             If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                                 Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                             End If

					        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						%>  
                        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
                        <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
					    &nbsp; 
                   </td>
				    <td noWrap align="right" class="questext2">
                    <input type="submit" name="btnAddCompany" id="btnAddCompany" value="Company" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='192'/>
						<input type="button" name="btnAddAgent" id="btnAddAgent" value="Agent" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='192'/>
						
					    <%
					        If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then%>
					           <%-- strValue = "OpenGenHelp(123,0);"--%>
                                <cc1:C1Menu ID="mnuExpenseOption" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                            ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
					          <%-- Response.Write("<input type='button' id='btnCommission' name='btnCommission' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='" & strValue & "' value='Add' />&nbsp;")--%>
					    <%    End If %>	
				    </td>
			    </tr>
			  </table>
			   <%FillGrid%>
	            <!----------Format Footer------------------------------------------------------>
			    <table cellspacing="0" cellpadding="1" width="100%" border="0">
				        <% If lblErrorMsg.Visible Then %>	
				        <tr>
					        <td align="left"  valign="top" class="BorderLeft BorderBottom">
						        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
					        </td>
				        </tr>
				        <%end if%>    
                 </table>
                 <%
                  Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
			      Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
                  %>
                          
	            <!-------------End Footer--------------------------------------------------------->			  
                <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
		    	<input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
			    <input type='hidden' id='hdInvID' name ='hdInvID' value='' />
                <input type='hidden' id="txtInvNO" name="txtInvNO" value='' />
                <input type='button' id='btnInv' name='btnInv' onclick='CallEntry()' style='width:0px;height:0px;visibility:hidden' />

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
