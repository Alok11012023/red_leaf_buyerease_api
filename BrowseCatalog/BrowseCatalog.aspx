<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.BrowseCatalog" CodeFile="BrowseCatalog.aspx.vb" enableEventValidation="false"  %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrBrowseCatalog" runat ="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    	<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
    
		var CurrentMode=1;
	// ================ Tree Functionality ===================================
	    function ConfigQACS(jContentID)
	        {
	        }
	    function ConfigAttentions(jFormID,jContentID,jUserID)
	        {
	        }
	    function ConfigRepCS(jContentID)
	        {
	        }
	    function PreLoadCS()
	        {
	        }
	        function ChangeMode()
	        {
	        }
	        function LoadCS(jContentID,iForceReload)
	        {
	        }
	    function LoadViaAjax(jContentID,jForceReload)
	        {
	        }
	    function ShowCSTree(jContentID)
	        {
	        }
    // ========================================================================
    
    // =================== Center Spread - Support Function ===================
		function ResetQAConfig(jContentID)
		    {
		    }
		    
		function QuickAccessView(jContentID)
		    {

		    }
		    
    // ======================================================================

	// ================ Exceptions ==========================================
	function OpenException(jExceptionType, jExceptionID, jExceptionDescr, jActTypeID, jSubActID, jSubActDs, jExceptionRole)
		{
		}
	// =============== End = Statistics =====================================

	// =================== Page Load ========================================
		function SetShortcuts()
	        {
	        }
	        function SearchItems()
	        {
	        
	            document.Form1.submit();
	        }
	        function NavigateTo(CId)
	        {
                var CatIds = eval('document.all.CatlogId');
    	        CatIds.value = CId;
    	        document.Form1.submit();
	        }
	        function ChangeView(objBtn)
	        {
	            var currentMode=<%=intMode %>;
	           
	            if(currentMode==0)
	            {
	           
	                currentMode=1;
	                objBtn.value='Grid';
	            }
	            else
	            {
	                currentMode=0;
	                objBtn.value='List';
	            }
	            var imgs= eval('document.all.hdViewMode'); 
	           
	             imgs.value=currentMode;
	            
    	        document.Form1.submit();
	        
	        }

		function pload()
			{
                InitJS('BrowseCatalog', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
                var imgs= eval('document.all.imgitems');
	            var imgnames= eval('document.all.hditems');
	            var imgPath;
	             
	            if (imgs ==undefined)
	            {
	                alert('No Items defined');
	                return;
	            }
	           
	             if (imgnames.length==undefined)
	             {
	             <%
                        Dim strValue, strValue2 as string
	                    strValue2 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "##IMGNAME##"
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                            & "?ImageName=" & Replace(strValue2,"\","\\")
                        strValue &= "&Width=260&Height=100"
                    %>
	             imgPath = strTrans("<%=strValue%>","##IMGNAME##",imgnames.value);
                    imgs.src=imgPath;
                   
	             return;
	             }
               for(i=0;i<imgnames.length;i++)
                  {
                    <%
	                    strValue2 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "##IMGNAME##"
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                            & "?ImageName=" & Replace(strValue2,"\","\\")
                        strValue &= "&Width=260&Height=100"
                    %>
                    imgPath = strTrans("<%=strValue%>","##IMGNAME##",imgnames[i].value);
                    imgs[i].src=imgPath;
                  }
                
			}
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
   		<asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
            <table width='100%' border='0' cellpadding='1' cellspacing='0'>
                <tr>
                    <td width='15%' valign='top' class='GroupBorderRigh'>
                        <table cellspacing='0' cellpadding='0' width='100%' border='0'>
                            <asp:Repeater ID="RepCatalogs" runat="server">
                                <HeaderTemplate>
                                    <tr class='GroupHead' height='20'>
                                        <td nowrap width='100%' align='center' class='GroupHead SmallCaps' colspan="2">Collection</td>
                                    </tr>
                                </HeaderTemplate>
                                <ItemTemplate>
                                    <tr height='20'>
                                        <td width='1%' align='center' valign='middle' class='GroupBorderLeft'>&nbsp;»&nbsp;</td>
                                        <td width='99%' align='left' valign='middle' class='GroupBorderRight'><a class='AncHomePage' href=javascript:NavigateTo("<%# DataBinder.Eval(Container, "DataItem.CollectionID") %>")>  <%# DataBinder.Eval(Container, "DataItem.CollectionName")%> </a></td>
                                    </tr>
                                </ItemTemplate>
                                <FooterTemplate>
                                    <tr>
                                        <td  class='GroupBorderTop FourPX' colspan=2>&nbsp;</td>
                                    </tr>
                                </FooterTemplate>
                            </asp:Repeater>    
                        </table>
                        <table cellspacing='0' cellpadding='0' width='100%' border='0'>
                                <tr class='' height='20'>
                                       <td nowrap width='100%' align='center' class='GroupHead SmallCaps' colspan="2">Search</td>
                                 </tr>
                                    <tr><td colspan="2" align='Right' valign='middle' class='GroupBorderLeft GroupBorderRight'>
                                        <input id="txtSearch" type="text"  name="txtSearch" runat="server" class="InputBorder questions" style="width: 100%; margin-top: 2px; margin-left: 2px; margin-right: 2px;" />
                                    </td></tr>
                                    <tr>
                                        <td width="1%" align='Right' valign='middle'  class='GroupBorderLeft questions Bold'>
                                            &nbsp;&nbsp;in&nbsp;
                                        </td>
                                        <td align='Right' valign='middle' class='GroupBorderRight'>
                                          
                                            <asp:DropDownList id='SelectCatagory' name='SelectCatagory' class='questions' style='width: 100%;' runat=server EnableViewState=true ></asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td Colspan="2" align='Right' valign='middle'  class='GroupBorderLeft  GroupBorderRight'>&nbsp;
                                            <input type='button' id='btnSearch' name='btnSearch' onclick='javascript:SearchItems()'  class='InputButtonBorder XXSmall' style='width: 80px;height: 20px; margin-top: 2px; margin-bottom: 2px; margin-right: 2px' Value = 'Search' />
                                        </td>
                                   </tr>
         
                                 <tr>
                                        <td  class='GroupBorderTop FourPX' colspan=2>&nbsp;</td>
                                 </tr>

                            </table>  
                    </td>
                    <td width='85%' class='GroupBorderLef' valign="top">
                        <table width='100%' border='0' cellpadding='2' cellspacing='0' style="margin-left: 0px">
                            <tr class='silver'>
                                <td nowrap width='50%' align='Left' class='questions Bold' colspan="3">Search:
                                <asp:Label ID="lblSearch" Text="" runat=server></asp:Label>
                                </td>

                                 <td noWrap align='Left' width='40%'>
					                <%					                    
					                    Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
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
						            <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px' />
					            </td>
                                <td nowrap width='10%' align='Right' class='questions'>
                                    <input type="button" value='<%=iif(intMode=0, "List" , "Grid" )%> View'  class='InputButtonBorder XXSmall' style='' onclick='javascript:ChangeView(this)'  />
                                &nbsp;</td>
                            </tr>
                        </table>
                        <table width='100%' border='0' cellpadding='2' cellspacing='0' style="margin-left: 0px">
			                <asp:Repeater ID="repItems" runat="server">
                                <HeaderTemplate>
                                    <tr class='silver' height='0'>
                                    <%
                                        If (intMode = 1) Then
                                            %>
                                            <td width='1%' align='center' valign='middle' class='BorderTopWhite BorderRightWhite XXSmall Bold'>&nbsp;</td>
                                            <td width='1%' align='center' valign='middle' class='BorderTopWhite BorderRightWhite XXSmall Bold'>Code</td>
                                            <td width='90%' align='center' valign='middle' class='BorderTopWhite BorderRightWhite XXSmall Bold'>Description</td>
                                            <td width='2%' align='center' valign='middle' class='BorderTopWhite BorderRightWhite XXSmall Bold'>Rate</td>
                                            <td width='6%' align='center' valign='middle' class='BorderTopWhite XXSmall Bold'>Vendor</td>
                                            <%
                                        End If
                                    %>
                                        
                                    </tr>
                                </HeaderTemplate>
                                <ItemTemplate>
                                    
                                        <%
                                        If (intMode = 1) Then
                                            %>
                                            <tr>
                                            <td width='1%' align='center' valign='bottom' class='BorderLeft BorderRight BorderBottom questions'>
                                                <img id='imgitems' src="../sysImages/blank.gif" />
                                            </td>
                                            <td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom questions'>
                                                <%#DataBinder.Eval(Container, "DataItem.ItemCode")%>
                                                <input type="hidden" id="hditems" name="hditems" style="height=0px;width=0px"  value ='<%# DataBinder.Eval(Container, "DataItem.Imagename") %>' />
                                            </td>
                                                <td width='90%' align='left'  valign='middle' class='BorderRight BorderBottom questions'><%# DataBinder.Eval(Container, "DataItem.itemDescr") %></td>
                                            </tr>
                                            <%
                                            Else
                                                If intCtr = intItemsPerRow Or intCtr = 0 Then
                                                    %>
                                                    <tr>
                                                    <%
                                                    
                                                End If
                                                %>
                                                <td  width='<%=100 / intItemsPerRow%>%' title='header=[<%# DataBinder.Eval(Container, "DataItem.ItemCode") %>] body=[Description : <%# DataBinder.Eval(Container, "DataItem.itemDescr") %> ]'">
                                                    <table width="100%" border=0 cellpadding=0 cellspacing=0>
                                                        <tr>
                                                            <td align='center' valign='middle' class='GroupBorderLeft GroupBorderRight GroupBorderTop'>
                                                                <img id='imgitems' src="../sysImages/blank.gif" style="margin-top: 2px"/>
                                                            </td>
                                                        </tr>
                                                        <tr>
                                                            <td align='center' valign='middle' class='GroupBorderLeft GroupBorderBottom GroupBorderRight AncHomePage'>
                                                                <%#DataBinder.Eval(Container, "DataItem.ItemCode")%>
                                                                <input  type=hidden id='hditems' name='hditems' value ='<%# DataBinder.Eval(Container, "DataItem.Imagename") %>' />
                                                            </td>
                                                        </tr>
                                                    </table>
                                                </td>
                                                
                                                <%
                                                    intCtr = intCtr + 1
                                                    If intCtr = intItemsPerRow Then
                                                        intCtr = 0
                                                    %>
                                                    </tr>
                                                    <%
                                                    End If
                                            End If
                                            
                                    %>
                                    
                                </ItemTemplate>
                            </asp:Repeater>    
                        </table>
                    </td>
               </tr>
               </table>
                        
             
		    <a name="ancLogout" id="ancLogout" runat="server" class="AncHomePage" style="height:0; width:0; visibility:hidden">Logout</a>
		<input type="hidden" id='CatlogId' name='CatlogId' />
		<input type="hidden" id='Catlogname' name='Catlogname' />
		<input type="hidden" id='hdViewMode' name='hdViewMode' value='<%=intMode %>' />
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
