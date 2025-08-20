<%@ Page Language="VB" AutoEventWireup="false" CodeFile="FeedbackList.aspx.vb" Inherits="BuyerEaseBH.FeedbackList" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" runat="server">
        <asp:ScriptManager ID="scmFeedBack" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
        <table cellspacing="0" cellpadding="0" border="0" width="100%">
            <tr class='GroupHead' height='20'>
		        <td colspan='5'>&nbsp;<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~338")%>&nbsp;</td>
		        <td align='right'>
		            <%If intOpenMode <> 1 Then %>
		                <input id='btnClose' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99")%>' name='btnClose'/>
		            <%End If %>
		            &nbsp;
		        </td>
	        </tr>    
	        <tr style="height:24">
			    <td colspan='2' noWrap align='left'>&nbsp;<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~41")%>
                    <select id="cboSearchType" name = "cboSearchType" runat ="server" class='InputBorder questext2' style='width:0px; visibility:hidden'>
                        <option value='0' >Inspection</option>
                        <option value='1' >PO</option>
                        <option value='2' >Item</option>
                        <option selected = 'selected' value='9' >ALL</option>
                    </select>
				    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
				    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					<%
					    sValue = "jsOpenReport(" & Chr(34) & "020" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					         & Chr(34) & FrontObject.FixURL(Trim(strParamstring), False) & Chr(34) & ", " _
					         & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					         & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					    Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 120px;height: 20px' type='button' " _
					        & " value='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~44") & "' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                    %>
			    </td>
			    <td noWrap align='left'>
                    <%                        
                        Response.Write("<a class='questions Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ",1)'>")
                        sValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~563") & " " & Format(intSelectedPage + 1, "##,##0") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~564") & " " & Format(intTotalPages, "##,##0")
                        sValue2 = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~563") & " " & Format(intSelectedPage + 1, "##,##0") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~564") & " " & Format(intTotalPages, "##,##0")
                        Response.Write(sValue & IIf(sValue <> sValue2, " " & sValue2, "") & "</a>&nbsp;")
                        If intTotalPages > 1 And intSelectedPage > 0 Then
                            Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                        End If
                        If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                            Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                        End If
                        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "' />")
                        Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "' />")
				    %>  
			        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
                    <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='Remove' style='width: 0px;height: 0px; visibility:hidden' />
				    &nbsp; 
				</td>
			    <td noWrap align='right'>
                    <cc1:C1Menu ID="mnuFeedBackList" runat="server" Orientation="Horizontal"
                        WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" 
                        ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="false"  />
                </td>
		    </tr>
        </table>     
           
        <%
            FillGrid()
            
            '' --Hidden Fields--------------------------------------
            Response.Write("<input type='hidden' id='hdRowID' name='hdRowID' />")
            Response.Write("<input type='button' id='btnRefreshFromChild' name='btnRefreshFromChild' style='visibility: hidden' onclick=SetAttributeByID('" & btnPageReload.ClientID & "','','click','') />")
            Response.Write("<input type='hidden' id='hdBulkActionType' name='hdBulkActionType' />")
            Response.Write("<input type='hidden' id='hdBulkActionParameter' name='hdBulkActionParameter' />")
            Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamstring)) & "' />")
            Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
            '' -----------------------------------------------------
			%>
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
    </form>
</body>
</html>
