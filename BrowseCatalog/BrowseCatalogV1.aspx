<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.BrowseCatalogV1" CodeFile="BrowseCatalogV1.aspx.vb" enableEventValidation="false"  %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat="server" id="hdrBrowse">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload('')" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
   
            var jkeywords;
            function CheckItemSelection(chkBox,chkItemID)
	            {
                    if(chkBox==null) return;
                    if(chkItemID==null) return;
                    var hd; var bChecked = false;               
                    var bReload = true;
                    if(chkBox.checked){bChecked = true;}
                    switch(chkBox.id){
                            case 'chkProdCat' :
                                hd= document.Form1.hdProdCatg;
                                break;
                            case 'chkProdSubCat' :
                                hd= document.Form1.hdProdSubCatg;
                                break;
                            case 'chkColl' :
                                hd= document.Form1.hdCollection;                       
                                break;
                            case 'chkSelectedItems' :
                                hd= document.Form1.hdSelectedItems; 
                                bReload=false;                       
                                break;  
                            case 'chkSelectProduct' :
                                hd= document.Form1.hdProduct;  
                                bReload=false;                      
                                break; 
                            case 'chkSelectCollection' :
                                hd= document.Form1.hdSelectCollection;   
                                bReload=false;                    
                                break;
                    }
                    if(hd==null) return;
                    if(bChecked)
                    {
                    var val=hd.value.match(chkItemID);
                    if(val==null ){
                        if(hd.value!="") hd.value=hd.value+"|"; 
                        hd.value = hd.value + chkItemID;
                        }
                    }
                    else
                    {
                        if(hd.value!="")  hd.value=hd.value.replace(chkItemID,""); 
                    }
                    if(bReload)
                    {
                    document.getElementById('<%=txtSearch.ClientID%>').value="";
                    document.Form1.hdSelectedItems.value="";
                    document.Form1.hdProduct.value="";
                    var btn = document.getElementById('<%=butGO.ClientID%>');
                    if(btn != null) btn.click();
                    }
                    }

                function CheckSelectedItems(msg)
	                {   
                    var i, chkCount=0;
                    var hd=document.Form1.hdSelectedItems;
                    if (hd == null) return false;
			        var str=hd.value.split("|");
                    for (i=0;i<str.length;i++)
                    { 
                        if(str[i].length==10){chkCount += 1;}
                    }
                    if(chkCount < 1) 
	                {
	                    alert('Select Item First');
	                    return false;
	                }  
			        return confirm(chkCount + ' item(s) is selected. '+msg);                 
		            }
                
                function FillCheckBoxs()
	            {   
                    var ck, hd;                  
                    ck = eval('document.all.chkSelectedItems');
                    hd = document.Form1.hdSelectedItems;
                    LoadCheckBoxs(ck,hd);
                    ck = eval('document.all.chkSelectProduct');
                    hd = document.Form1.hdProduct;                     
                    LoadCheckBoxs(ck,hd);
                    ck = eval('document.all.chkSelectCollection');
                    hd = document.Form1.hdSelectCollection;
                    LoadCheckBoxs(ck,hd);                    
		        }

                function LoadCheckBoxs(ck,hd)
                {
                    var i;
                    if (ck == null) return;
                    if (hd == null || hd.value.length<10) return;
                    if(ck.length==undefined)
                    {
                        var val=hd.value.match(ck.value);
                        if(val!=null )
                        ck.checked=true;
                        return;
                    }
                    for(i=0;i<ck.length;i++)
                    {
                        var val=hd.value.match(ck[i].value);
                        if(val!=null ) ck[i].checked=true;
                    }
                }
       
                function ShowItemMaster(jRowID)
                {
                    if(<%=intItemMasterType%>==1){  window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID="+jRowID+"&Mode=1&Param="); }
                    else{ window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/BrowseCatalog/ItemMasterDetails.aspx?OptionId=301061000&pRowID="+jRowID+"&Mode=1&Param="); }
                }
      
                function ImageLoad()
                {
                    var i=0;
                    var imgs = eval('document.all.imgitems');
	                var imgnames = eval('document.all.hditems');
                    if (imgs ==null)
	                {
	                    alert('No Items defined');
	                    return;
	                }
                    ImgLoad (i,imgs,imgnames);
                }    

                function ImgLoad(i,imgs,imgnames)
                {
                    var imgPath;
                    if(imgnames.length==undefined)
                    {
                        <%
                        strImgValue2 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "##IMGNAME##"
                        strImgValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                                        & "?ImageName=" & Replace(strImgValue2,"\","\\")
                        strImgValue &= "&Width=260&Height=100"
                        %>
                        imgPath = strTrans("<%=strImgValue%>","##IMGNAME##",imgnames.value);
                        imgs.src=imgPath;
                        return;
                    }
                    if(i<imgnames.length)
                    {
                        <%
                	        strImgValue2 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "##IMGNAME##"
                            strImgValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                                & "?ImageName=" & Replace(strImgValue2,"\","\\")
                            strImgValue &= "&Width=260&Height=100"
                        %>
                        imgPath = strTrans("<%=strImgValue%>","##IMGNAME##",imgnames[i].value);
                        imgs[i].src=imgPath;
                        i++;
                        setTimeout( function() {ImgLoad (i,imgs,imgnames);},20);
                    } 
                }    

                function setClientShown(source, eventArgs)
                {
                    var xyz= document.getElementById('<%=txtSearch.ClientID %>');
                    var arrVal=xyz.value.split(',');
                    if (arrVal.length>1)
                        jkeywords = xyz.value.substring(0,xyz.value.length - arrVal[arrVal.length-1].length );
                    else
                        jkeywords = '';
                }

                function setSelected(source, eventArgs){
                    var xyz= document.getElementById('<%=txtSearch.ClientID %>');
                    xyz.value = jkeywords + xyz.value ;
                }

             

                function CallCollectionHelp()
		        {
		            if(CheckSelectedItems('Do you want to add item(s) in Collection?')==false) return false;
		            window.open(" <%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)  %>/helps/HelpForm.aspx?HelpNo=954&IdField=hdSelectCollection&TextField=hdCollectionDescr&TextAlso=T&ShowCheckBox=1&SearchOn=","_blank","toolbars=no, scrollbars, status=no, width=360, height=360");
		        }

                function UpdateCollection()
                {
                    if(IsBlank(document.Form1.hdSelectCollection.value)) return;
                    document.Form1.btnChangeCollectionNow.click();
		        }
             
		        function pload(StatusMsg)
		        {   
                    InitJS('BrowseCatalogV1', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
                    document.getElementById('<%=butGO.ClientID%>').focus();  
                    ImageLoad(); FillCheckBoxs();                 
                    if (!IsBlank(StatusMsg))  setTimeout('jsShowRemoveList(StatusMsg)',500);

                    dropdowncontent.init("lnkSearchProduct", "left-bottom", 500, 'mouseover');
                    dropdowncontent.init("lnkVisibility", "left-bottom", 500, 'mouseover');                                           
  		        }
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>
        
            <table width='100%' border='0' cellpadding='1' cellspacing='0'>
                <tr>
                    <td width='20%' valign='top' class='GroupBorderRigh'>
                         <%
                             DisplayProdcutCategoryTree()
                         %>

                        <table cellspacing='0' cellpadding='0' width='100%' border='0'>
                            <tr><td width="100%">
                            <asp:Repeater ID="RepCatalogs" runat="server">
                                <HeaderTemplate>
                                    <tr class='GroupHead' style="height:20">
                                        <td nowrap width='100%' align='center' class='GroupHead SmallCaps' colspan="2">Collection</td>
                                    </tr>
                                </HeaderTemplate>
                                <ItemTemplate>
                                    <tr style="height:20">
                                        <td width='1%' align="left" valign='middle' class='GroupBorderLeft GroupBorderRight'>
                                         &nbsp;  <input id="chkColl" type="checkbox" onclick="CheckItemSelection(this,'<%# DataBinder.Eval(Container, "DataItem.CollectionID") %>');" />                                              
                                         <%# DataBinder.Eval(Container, "DataItem.CollectionName")%> </td>
                                    </tr>
                                </ItemTemplate>
                                <FooterTemplate>
                                    <tr>
                                        <td  class='GroupBorderTop FourPX' colspan="2">&nbsp;</td>
                                    </tr>
                                </FooterTemplate>
                            </asp:Repeater>    
                            </td>
                            </tr>                           
                        </table>                     
                    </td>
                    <td width='80%' class='GroupBorderLef' valign="top">
                        <asp:UpdatePanel ID="upPanelItemDetail" runat="server" UpdateMode="Conditional">
                            <ContentTemplate>      
                               <table width='100%' border='0' cellpadding='2' cellspacing='0' style="margin-left: 0px">
                                    <tr class='silver'>
                                        <td nowrap width='30%' align='left' class='questions Bold'>Search:
                                            <asp:TextBox ID="txtSearch" runat="server" class="XXSmall" ></asp:TextBox>
                                        </td>

                                         <td nowrap align='center' class='questions Bold' width='40%'>
                                            <a class='questext Bold' href='javascript:GoToPageByID(0,<%=intTotalPages%>,"<%=butGO.ClientID %>")' >
                                             Pages: <%=Format(intSelectedPage + 1, "##,##0")%>  of <%=Format(intTotalPages, "##,##0")%> </a>
                                              <% If (intTotalPages > 1 And intSelectedPage > 0) Then%>
                                                <input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1,<%=intTotalPages%>,"<%=butGO.ClientID %>")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />
                                             <% End If%>
                                             <% If (intTotalPages > 1 And intSelectedPage < intTotalPages - 1) Then%>
                                                <input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1,<%=intTotalPages%>,"<%=butGO.ClientID %>")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />
                                             <% End If%>
                                             
                                            <input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='<%=intSelectedPage%>'/>
                                            <input type='hidden' id='hdPageSize' name='hdPageSize' value='<%=intPageSize%>'/>
                                            
					                     </td>
                                         <td nowrap align='right' width='39%' >                                  
                                         <b id="lnkSearchProduct"  class='questions Bold' rel="divProductList">Select Product(s) &nbsp;&nbsp;</b>
                                            <div id="divProductList" style="position:absolute; visibility: hidden; background-color: white; width: 250px;">
                                              <table cellspacing='0' cellpadding='0' width='100%' border='0'>                           
                                                <asp:Repeater ID="repProduct" runat="server">
                                                <HeaderTemplate>
                                                 <tr class='GroupHead' style="height:20">
                                                    <td nowrap width='100%' align='center' class='GroupHead SmallCaps'>Product(s)</td>
                                                </tr>
                                                </HeaderTemplate>
                                                    <ItemTemplate>
                                                        <tr style="height:20">
                                                            <td width='100%' align="left" valign='middle' class='GroupBorderLeft GroupBorderRight'>
                                                             &nbsp;  <input id="chkSelectProduct" name="chkSelectProduct" type="checkbox"  value='<%# DataBinder.Eval(Container, "DataItem.ProdID") %>'  onclick="CheckItemSelection(this,'<%# DataBinder.Eval(Container, "DataItem.ProdID") %>');" />                                              
                                                             <%# DataBinder.Eval(Container, "DataItem.ProdDescr")%> </td>
                                                        </tr>
                                                    </ItemTemplate>   
                                                    <FooterTemplate>
                                                    <tr>
                                                    <td  class='GroupBorderLeft GroupBorderRight GroupBorderBottom'>&nbsp;</td>
                                                    </tr>
                                                    </FooterTemplate>                             
                                                </asp:Repeater>                                                        
                                                </table>    
                                                </div>
                                        <b id="lnkVisibility"  class='questions Bold' rel="divVisibility">Change Visibility&nbsp;&nbsp;</b>
                                            <div id="divVisibility" style="position:absolute; visibility: hidden; background-color: white; width: 200px;">
                                            <table cellspacing='0' cellpadding='0' width='100%' border='0'> 
                                            <tr style='height:24;'>
                                            <td nowrap width="100%" align="center" class="GroupHead SmallCaps">Visibility</td>
                                            </tr>     
                                            <tr>
                                            <td width='100%' align="left" valign='middle' class='GroupBorderLeft GroupBorderRight'>                            
                                            &nbsp; <input type='radio' id='rdItemShow' style='width:10px' value='0' name='rdItemShow' onclick='javascript:SetRadioValue(this, document.Form1.hdItemShow)' >&nbsp; Hide <br />
                                            &nbsp; <input type='radio' id='rdItemShow' style='width:10px' value='1' name='rdItemShow' onclick='javascript:SetRadioValue(this, document.Form1.hdItemShow)' />&nbsp; B2B - Private <br />
                                            &nbsp; <input type='radio' id='rdItemShow' style='width:10px' value='2' name='rdItemShow' onclick='javascript:SetRadioValue(this, document.Form1.hdItemShow)' />&nbsp; B2C - Public <br /><br />
                                            </td>
                                            </tr> 
                                            <tr style="height:20">
                                            <td width='100%' align="left" valign='middle' class='GroupBorderLeft GroupBorderRight GroupBorderBottom'>
                                            &nbsp;<asp:Button ID="butVisibilitySave" runat="server" Text="Update" class="InputButtonBorder XXSmall" OnClick="btnChangeVisibility_Click"  /><br /><br />
                                            </td>
                                            </tr>                                                                                    
                                            </table>    
                                            </div>
					                    </td>
                                        <td nowrap width='1%' align='right' class='questions'>
                                            <asp:Button ID="butGO" runat="server" Text="GO" OnClick="btnGo_Click" class="InputButtonBorder XXSmall" />
                                            <input name="butChangeCollection" id="butChangeCollection"  style='WIDTH: 110px;' value=" Add To Collection " class="InputButtonBorder XXSmall" onclick="CallCollectionHelp()" />                                      
                                            <input id='btnChangeCollectionNow' class='InputButtonBorder XXSmall' style='WIDTH: 0px; HEIGHT: 0px' type='submit' value='Update' name='btnChangeCollectionNow' runat='server' />                                   
                                            <asp:Button ID="butAddToCart" runat="server" Text="Add To Cart" class="InputButtonBorder XXSmall" OnClick="btnAddToCart_Click" />                                  
                                        </td> 
                                    </tr>
                                </table>
                               <table width='100%' border='0' cellpadding='2' cellspacing='0' style="margin-left: 0px">
			                        <asp:Repeater ID="repItems" runat="server">
                                        <ItemTemplate>                                    
                                                <%
                                                    If intCtr = intItemsPerRow Or intCtr = 0 Then
                                                            %>
                                                            <tr>
                                                            <%
                                                            End If
                                                        %>
                                                        <td  width='<%=100 / intItemsPerRow%>%' title='header=[<%# DataBinder.Eval(Container, "DataItem.ItemCode") %>] body=[Description : <%# DataBinder.Eval(Container, "DataItem.itemDescr") %> ]'">
                                                            <table width="100%" border="0" cellpadding="0" cellspacing="0">
                                                                <tr>
                                                                    <td align='center' valign='middle' class='GroupBorderLeft GroupBorderRight GroupBorderTop'>
                                                                       <img id="imgitems" src="../sysImages/blank.gif" alt="" style="margin-top: 2px; cursor: hand"  onclick = "javascript:ShowItemMaster('<%#DataBinder.Eval(Container,"DataItem.pRowID")%>');" />
                                                                    </td>
                                                                </tr>
                                                                <tr>
                                                                    <td align='center' valign='middle' class='GroupBorderLeft GroupBorderBottom GroupBorderRight AncHomePage'>
                                                                        <input id="chkSelectedItems" name="chkSelectedItems" type="checkbox" value='<%# DataBinder.Eval(Container, "DataItem.pRowID") %>' onclick="CheckItemSelection(this,'<%# DataBinder.Eval(Container, "DataItem.pRowID") %>');" />
                                                                        <%#DataBinder.Eval(Container, "DataItem.ItemCode")%>
                                                                        <input type="hidden" id="hditems" name="hditems" value ='<%# DataBinder.Eval(Container, "DataItem.Imagename") %>' />                                                               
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
                                            %>
                                    
                                        </ItemTemplate>
                                    </asp:Repeater>    
                                </table>
                               
                               <ajaxToolkit:AutoCompleteExtender ID="AutoComExt_txtGo" runat="server" TargetControlID="txtSearch"
                                MinimumPrefixLength="1" EnableCaching="true" CompletionSetCount="20" CompletionInterval="100" 
                                    ServiceMethod="GetKeyWords" OnClientItemSelected="setSelected" OnClientShown="setClientShown" >
                               </ajaxToolkit:AutoCompleteExtender>
                             </ContentTemplate>
                             <Triggers>
                                <asp:AsyncPostBackTrigger ControlID="butGO" EventName="click" />
                                <asp:AsyncPostBackTrigger ControlID="butVisibilitySave" EventName="click" />
                                <asp:AsyncPostBackTrigger ControlID="butAddToCart" EventName="click" />                   
                             </Triggers>
                        </asp:UpdatePanel>  
                    </td>
                </tr>
            </table>        
           
            <asp:HiddenField ID="hdProdCatg" runat="server" />
            <asp:HiddenField ID="hdProdSubCatg" runat="server" />
            <asp:HiddenField ID="hdCollection" runat="server" />  
            <asp:HiddenField ID="hdSelectedItems" runat="server" />  
            <asp:HiddenField ID="hdProduct" runat="server" />  
            <asp:HiddenField ID="hdSelectCollection" runat="server" />   
            <asp:HiddenField ID="hdItemShow" runat="server" />
            <input type="text" name="hdCollectionDescr" id="hdCollectionDescr" runat = "server" style="width:0px; height :0px" onfocus="UpdateCollection()"/>	    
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
