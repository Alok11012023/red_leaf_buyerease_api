<%@ Page Language="VB" MasterPageFile="~/Project.master" AutoEventWireup="false" CodeFile="POItemListHelp.aspx.vb" Inherits="BuyerEaseBH.POItemListHelp" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
	<meta http-equiv="X-UA-Compatible" content="IE=9" />
	
	<table cellspacing="0" cellpadding="2" width="100%" border="0">
		<tr class="GroupHead" height='22'>
			<td align="left" colspan="3">
				&nbsp;PO Item Details&nbsp;
			</td>
			<td align="right" colspan="1">
				<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnHome" />
			</td>
		</tr>
        <% 
        %>
		<!----- Search, Page Compbo ----------------------->
		<tr>
			<td width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">&nbsp;Search&nbsp;</td>
			<td width="28%" class="BorderRight BorderBottom" nowrap>
				<input id="txtSearch" class='InputBorder' style="WIDTH: 160px" type="text" name="txtSearch" runat="server" /> 
				<input id="btnSearchGo" type="button" value="Go" name="btnSearchGo" class="InputButtonBorder XXSmall" style="height: 20px" runat="server"/>
				<%--<%
				    sValue = "jsOpenReport(" & Chr(34) & IIf(Trim(strGroupHdrID) = "", "018", IIf(Val(strPOTypeID) > 50, "018PO", "018SO")) & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
				        & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
				        & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
				        & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
				    Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 90px;height: 20px' type='button' " _
				    & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                %>--%>
			</td>
            <td noWrap align='right'>&nbsp;
                <input  type="submit" id="btnSaveData" name="btnSaveData"  value="Select" class="InputButtonBorder XXSmall" runat="server" style='WIDTH: 60px; HEIGHT: 20px' />
			</td>
			<td noWrap align='right'>
                <%
                    Response.Write("<a class='questions Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                    Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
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