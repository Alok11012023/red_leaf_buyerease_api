<%@ Page Language="vb" MasterPageFile="~/Project.master" AutoEventWireup="false" Inherits="BuyerEaseBH.CompanyInfo" CodeFile="CompanyInfo.aspx.vb" %>
<asp:Content ID="mycontent" ContentPlaceHolderID="MainContent" runat="server">
		<link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
		<meta content="Microsoft Visual Studio.NET 7.0" name="GENERATOR" />
		<meta content="Visual Basic 7.0" name="CODE_LANGUAGE" />
		<meta content="JavaScript" name="vs_defaultClientScript" />
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema" />
		<script type="text/javascript" language="javascript" src="../../Scripts/JavaScripts.js"></script>
		
		
        
		
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
                <!----- Header ----------------------------------------------------------------------------------------------->
				<tr class="GroupHead" style="height:22">
					<td noWrap align="left" colspan="6"><a name="Top">&nbsp;Company Details</a></td>
					<td noWrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnBack" tabindex='89'/> &nbsp;
					</td>
				</tr>
				<!-- Name & Email ---------------------------->
				<tr height='20px'>
					<td width='5%' noWrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Name&nbsp;</td>
					<td width='55%' noWrap colspan='4' class="BorderRight BorderBottom">
						<%Response.Write("" & Replace(dtHdr.Rows(0).Item("Name"), "'", "&#39;") & "")%>
					</td>
					<td width='5%' noWrap class="BorderRight BorderBottom" valign="middle">&nbsp;Email&nbsp;</td>
					<td width='35%' noWrap class="BorderRight BorderBottom">
						<%Response.write("" & Replace( dtHdr.rows(0).item("Email"), "'", "&#39;") & "")%>
					</td>
				</tr>
				<!-- Display Name, Short Name & Web ------->
				<tr height='20px'>
					<td noWrap width='5%' class="BorderLeft BorderRight BorderBottom">&nbsp;Display As&nbsp;</td>
					<td noWrap width='35%' colspan='2' class="BorderRight BorderBottom">
						<%
						    Response.write("" & Replace( Trim(CommonFxn.SystemValues.Item("CompanyName")), "'", "&#39;") & "")
						%>
					</td>
					<td noWrap width='5%' class="BorderRight BorderBottom" width="2%">&nbsp;Short Name&nbsp;</td>
					<td noWrap width='15%' class="BorderRight BorderBottom">
						<%Response.write("" & Replace( dtHdr.rows(0).item("Abbrv"), "'", "&#39;") & "")%>
					</td>
					<td width='5%' noWrap class="BorderRight BorderBottom" valign="middle">&nbsp;Web&nbsp;</td>
					<td width='35%' noWrap class="BorderRight BorderBottom">
						<%Response.write("" & Replace( dtHdr.rows(0).item("WebUrl"), "'", "&#39;") & "")%>
					</td>
				</tr>
				<!-- Address & Phone 1 -->
				<tr height='20px'>
					<td noWrap rowspan='4' class="BorderLeft BorderRight BorderBottom" valign="top">&nbsp;Address&nbsp;</td>
					<td noWrap rowspan='2' colspan='4' class="BorderRight BorderBottom">
						<%Response.write("" & dtHdr.rows(0).item("Address") & "")%>
					</td>
					<td width='5%' noWrap class="BorderRight" valign="middle">&nbsp;Phone&nbsp;</td>
					<td width='35%' noWrap class="BorderRight BorderBottom">
						<%Response.write("" & Replace( dtHdr.rows(0).item("PhoneNo1"), "'", "&#39;") & "")%>
					</td>
				</tr>
				<!-- Phone 2 -->
				<tr height='20px'>
					<td width='5%' noWrap class="BorderRight" valign="middle">&nbsp;</td>
					<td width='35%' noWrap class="BorderRight BorderBottom">
						<%Response.write("" & Replace( dtHdr.rows(0).item("PhoneNo2"), "'", "&#39;") & "")%>
					</td>
				</tr>
				<!-- City, Zip, & Phone 3 -->
				<tr height='20px'>
					<td noWrap class="BorderRight BorderBottom" width="1%">&nbsp;City&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom">
						<%Response.write("" & Replace( dtHdr.rows(0).item("City"), "'", "&#39;") & "")%>
					</td>
					<td noWrap class="BorderRight BorderBottom">&nbsp;State&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom">
						<%Response.write("" & Replace( dtHdr.rows(0).item("State"), "'", "&#39;") & "")%>
					</td>
					<td width='5%' noWrap class="BorderRight BorderBottom" valign="middle">&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom">
						<%Response.write("" & Replace( dtHdr.rows(0).item("PhoneNo3"), "'", "&#39;") & "")%>
					</td>
				</tr>
				<!-- State, Country, & Fax -->
				<tr height='20px'>
					<td noWrap class="BorderRight BorderBottom">&nbsp;Zip&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom">
						<%Response.write("" & Replace( dtHdr.rows(0).item("Zip"), "'", "&#39;") & "")%>
					</td>
					<td noWrap class="BorderRight BorderBottom">&nbsp;Country&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom">
						<%
						Response.write("" & Replace( dtHdr.rows(0).item("CountryName"), "'", "&#39;") & "")
						%>
					</td>
					<td noWrap class="BorderRight BorderBottom">&nbsp;Fax&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom">
						<%Response.write("" & Replace(dtHdr.rows(0).item("Fax"), "'", "&#39;") & "")%>
					</td>
				</tr>
				<tr>
					<td colspan="7" >&nbsp;</td>
				</tr>
		    </table>
		    
		    <%
		    DisplayHolidays
			%>
                <!------------------------------------------------------------------------------------------------------------>

		</asp:Content>
	