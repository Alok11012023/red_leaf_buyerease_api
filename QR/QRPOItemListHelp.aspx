<%@ Page Language="VB" MasterPageFile="~/Project.master" AutoEventWireup="false" CodeFile="QRPOItemListHelp.aspx.vb" Inherits="BuyerEaseBH.QRPOItemListHelp" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
	<meta http-equiv="X-UA-Compatible" content="IE=9" />
	
	<table cellspacing="0" cellpadding="2" width="100%" border="0">
		<tr class="GroupHead" height='22'>
			<td align="left" colspan="3">
				<%= "&nbsp;" & IIf(strQRHdrID = "", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~541"), POFxn.GetPOTypeDescr("", strPOTypeID) & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~542") & " - " & FrontObject.removeZeros(strQRHdrID, 3)) & "&nbsp;"%> <!-- 'PO Item Details'	(51~541), ' Item Details - ' (51~542) -->
			</td>
			<td align="right" colspan="1">
				<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99") %>' name="btnHome" /> <!-- 'Exit'-->
			</td>
		</tr>
        <% 
            DisplayQRHeader()
        %>
		<!----- Search, Page Compbo ----------------------->
		<tr>
			<td width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">&nbsp;<%= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~41")%>&nbsp;</td> <!-- Caption = 'Search' -->
			<td width="28%" class="BorderRight BorderBottom" nowrap>
				<input id="txtSearch" class='InputBorder' style="WIDTH: 160px" type="text" name="txtSearch" runat="server" /> 
				<input id="btnSearchGo" type="button" value="Go" name="btnSearchGo" class="InputButtonBorder XXSmall" style="height: 20px" runat="server"/>
				<%
				    sValue = "jsOpenReport(" & Chr(34) & IIf(Trim(strQRHdrID) = "", "018", IIf(Val(strPOTypeID) > 50, "018PO", "018SO")) & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
				        & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
				        & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
				        & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
				    Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 90px;height: 20px' type='button' " _
				    & " value='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~44") & "' name='btnAdvSearch' onclick='javascript:" & sValue & "' />") ' Caption = 'Adv Search'
                %>
			</td>
            <td noWrap align='right'>&nbsp;
                <input  type="submit" id="btnSaveData" name="btnSaveData"  value="Select" class="InputButtonBorder XXSmall" runat="server" style='WIDTH: 60px; HEIGHT: 20px' />
			</td>
			<td noWrap align='right'>
                <%
                    Response.Write("<a class='questions Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                    Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~563") & ": " & Format(intSelectedPage + 1, "##,##0") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~564") & " " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                    If intTotalPages > 1 And intSelectedPage > 0 Then
                        Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                        Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "' />")
                    Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "' />")
				%>

				<input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility: hidden' />
                &nbsp;
			</td>
		</tr>
	</table>
	<%
	    FillGrid()
	    
	    '' --Hidden Fields--------------------------------------
	    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
	    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
	    '' -----------------------------------------------------
	%>
    <table cellspacing="0" cellpadding="0" width="100%" border="0">
        <tr><td width="100%">&nbsp;&nbsp;<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;&nbsp;</td></tr>
    </table>
   
	<input type='hidden' id = 'hdSaveValue' name = 'hdSaveValue' runat="server" />

</asp:Content>