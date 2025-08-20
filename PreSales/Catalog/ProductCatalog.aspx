<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProductCatalog" CodeFile="ProductCatalog.aspx.vb" enableEventValidation="false"  %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat="server" id="hdrBrowse">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
        <script type="text/javascript">
            function OpenHelp(HelpID, ID, Text) {
                window.open("../../helps/HelpForm.aspx?HelpNo=" + HelpID + "&IdField=" + ID + "&TextField="+ Text +"&TextAlso=T"); //,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
            }

            function Go() {
                var btn = GetObjectByID('btnGO');
                if (btn != null && btn != undefined)
                    btn.click();
            }
        </script>
	</head>
	<body onload="pload('')" style="margin: 0 0 0 0">
    	<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>        
            <table width='100%' border='0' cellpadding='1' cellspacing='0'>
                <tr>
                    <td width='20%' valign='top' class='GroupBorderRight'>
                    <%If CommonFxn.User.LoggedIn Then%>
                        <div style="border:1px solid #333;">
                            <table cellspacing="0">
                                <tr>
                                    <td width='100%' align='center' valign='middle' class='GroupHead SmallCaps' colspan='3'>Search</td>
                                </tr>
                                <tr>
					                <td width="2%" valign="middle">Vendor</td>
		    			            <td><input id='hdVendor' name='hdVendor' type='text' value='' class='' style='width:100%' /></td>
					                <td align="left">&nbsp;
                                        <%
                                            Response.Write("<IMG style='CURSOR: pointer;' onclick=javascript:OpenHelp(209,'hdVendorID','hdVendor') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
		    			                %>
			    		            </td>
				                </tr>
                                <tr>
					                <td width="2%" valign="middle">Customer</td>
		    			            <td>
			    		                <input id='hdCustomer' name='hdCustomer' type='text' value='' class='' style='width:100%' />&nbsp;                                        
 					                </td>
					                <td align="left">&nbsp;
                                        <%
                                            Response.Write("<IMG style='CURSOR: pointer;' onclick=javascript:OpenHelp(208,'hdCustomerID','hdCustomer') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
		    			                %>
			    		            </td>
				                </tr>
                                <tr>
					                <td width="2%" valign="middle"></td>		    			            
					                <td></td>
                                    <td align="left">
                                        <input type="button" id="btnGO1" value =" GO " onclick="javascript:Go()" class="InputButtonBorder XXSmall" />		    			                
			    		            </td>                                    
				                </tr>
                            </table>
                        </div>&nbsp;
                        <%End If %>

                         <%
                             DisplayProdcutCategory()
                         %>
                         <br />
                         <%
                             DisplayCollection()
                         %>  
                         <br />
                         <%
                             DisplaySeason()
                         %>  
                         <br />
                         <%
                             DisplayOffer()
                         %>     
                    </td>
                    <td width='80%' class='GroupBorderLef' valign="top">
                        <asp:UpdatePanel ID="upPanelItemDetail" runat="server" UpdateMode="Conditional">
                            <ContentTemplate>
                               <table width='100%' border='0' cellpadding='2' cellspacing='0' style="margin-left: 0px">
                                    <tr>
                                        <td nowrap width='30%' align='left' class='questext2 Bold'>Search:
                                            <asp:TextBox ID="txtSearch" runat="server" class="XXSmall" ></asp:TextBox>
                                             <ajaxToolkit:AutoCompleteExtender ID="AutoComExt_txtGo" runat="server" TargetControlID="txtSearch"
                                                MinimumPrefixLength="1" EnableCaching="true" CompletionSetCount="10" CompletionInterval="200" 
                                                ServiceMethod="GetKeyWords" OnClientItemSelected="setSelected" OnClientShown="setClientShown" >
                                            </ajaxToolkit:AutoCompleteExtender>
                                        </td>
                                         <td nowrap align='center' class='questext2 Bold' width='40%'>
                                            <a class='questext Bold' href='javascript:GoToPageByID(0,<%=intTotalPages%>,"<%=btnGO.ClientID %>")' >
                                             Pages: <%=Format(intSelectedPage + 1, "##,##0")%>  of <%=Format(intTotalPages, "##,##0")%> </a>
                                              <% If (intTotalPages > 1 And intSelectedPage > 0) Then%>
                                                <input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1,<%=intTotalPages%>,"<%=btnGO.ClientID %>")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />
                                             <% End If%>
                                             <% If (intTotalPages > 1 And intSelectedPage < intTotalPages - 1) Then%>
                                                <input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1,<%=intTotalPages%>,"<%=btnGO.ClientID %>")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />
                                             <% End If%>
                                             <input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='<%=intSelectedPage%>'/>
                                             <input type='hidden' id='hdPageSize' name='hdPageSize' value='<%=intPageSize%>'/>
					                     </td>
                                         <td nowrap align='right' width='1%' >
                                            <b id="lnkSearchProduct"  class='questext2 Bold' rel="divProductList">Select Product(s) &nbsp;&nbsp;</b>
                                            <div id="divProductList" style="position:absolute; visibility: hidden; background-color: white; width: 250px;">
                                                <div id='divProduct_Table' name='divProduct_Table'  style="border-color:Silver; width:100%" />
                                            </div>
                                          </td>
                                          <%  If blnAdmin Then %>
                                         <td nowrap align='right' width='1%' >
                                            <b id="lnkVisibility"  class='questext2 Bold' rel="divVisibility">Change Visibility&nbsp;&nbsp;</b>
                                            <div id="divVisibility" style="position:absolute; visibility: hidden; background-color: white; width: 200px;">
                                               <div id='divVisibility_Table' name='divVisibility_Table' style="border-color:Silver; width:100%" />
                                            </div>
					                    </td>
                                        <%    End If%>
                                        <td nowrap width='28%' align='right' class='questext2'>
                                            <input type="submit" id="btnChangeCollectionNow" name="btnChangeCollectionNow" runat="server" onfocus="" style="WIDTH: 0px; HEIGHT: 0px; visibility:hidden" />
                                            <asp:Button ID="btnVisibilitySave" runat="server" OnClick="btnChangeVisibility_Click"  style="WIDTH: 0px; HEIGHT: 0px; visibility:hidden" />
                                            <asp:Button ID="btnGO" Text =" GO " runat="server" OnClick="btnGo_Click" class="InputButtonBorder XXSmall" />
                                            <%  If blnAdmin Then %>
                                                   <input type="button" id="btnChangeCollection" name="btnChangeCollection" value=" Add To Collection " style='WIDTH: 110px;' class="InputButtonBorder XXSmall" onclick="CallCollectionHelp()" />  
                                            <%    End If%>
                                           
                                            <asp:Button ID="btnAddToCart" Text=" Add To Cart " runat="server" OnClick="btnAddToCart_Click" class="InputButtonBorder XXSmall" />
                                        </td>
                                    </tr>
                                    <tr>
                                        <td colspan='5' width='100%' >
                                            <div id='divImage_Table' name='divImage_Table' style="border-color:Silver; width:100%" />
                                        </td>
                                    </tr>
                                </table>
                             </ContentTemplate>
                             <Triggers>
                                <asp:AsyncPostBackTrigger ControlID="btnGO" EventName="click" />
                                <asp:AsyncPostBackTrigger ControlID="btnVisibilitySave" EventName="click" />
                                <asp:AsyncPostBackTrigger ControlID="btnAddToCart" EventName="click" />
                             </Triggers>
                        </asp:UpdatePanel>  
                    </td>
                </tr>
            </table>
            <%
                Response.Write("<table>")
                Response.Write("<tr>")
                Response.Write("<td align='right'>")
                Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                        & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow = 0 And IsApplicable > 0").Length > 0, "", "hidden") & "' " _
                        & " href='javascript:RestoreFormContent()' class='questext2 XXSmall'>Restore Hidden Components</a>")
                Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                Response.Write("</td>")
                Response.Write(" </tr>")
                Response.Write("</table>")
             %>
            <input type="hidden" id ="hdProdCatg" name ="hdProdCatg" runat="server" />
            <input type="hidden" id ="hdProdSubCatg" name ="hdProdSubCatg" runat="server" />
            <input type="hidden" id ="hdCollection" name ="hdCollection" runat="server" />
            <input type="hidden" id ="hdSeason" name ="hdSeason" runat="server" />
            <input type="hidden" id ="hdItems" name ="hdItems" runat="server" />
            <input type="hidden" id ="hdProduct" name ="hdProduct" runat="server" />
            <input type='hidden' id='hdCustomerID' name='hdCustomerID' runat="server" />
            <input type='hidden' id='hdVendorID' name='hdVendorID' runat="server" />
            <input type="hidden" id ="hdSelectedCollectionID" name ="hdSelectedCollectionID" />
            <input type="text" name="hdSelectedCollectionDescr" id="hdSelectedCollectionDescr" style="width:0px; height :0px; visibility:hidden;"/>
            <input type="hidden" id ="hdOffer" name ="hdOffer" runat="server" />

            <script type="text/javascript" language="javascript">
                dropdowncontent.init("lnkSearchProduct", "left-bottom", 500, 'mouseover');  //anchorID, position, glide duration, revealBehavior
                dropdowncontent.init("lnkVisibility", "left-bottom", 500, 'mouseover');
            </script>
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
