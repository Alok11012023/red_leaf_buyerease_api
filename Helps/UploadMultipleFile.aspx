<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UploadMultipleFile" CodeFile="UploadMultipleFile.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaster" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
    <link id="cssUploadify" runat ="server"  rel="stylesheet" type="text/css" />
    <link id="cssUploadifyProgressBar" runat ="server"  rel="stylesheet" type="text/css" />   
</head>
<%--<body onload="javascript:pload()" style="margin: 0 0 0 0">--%>
<body  style="margin: 0 0 0 0">
		<form id="Form1" method="post" enctype="multipart/form-data" runat="server" >
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>
		<table cellspacing="0" cellpadding="1" width="100%" border="0">
			<tr class="GroupHead" style="height:22">
				<td nowrap colspan="2" width="80%" id ="tdTopHeader" name = "tdTopHeader" runat ="server" align="left" valign="middle" class = "GroupHead"></td>
				<td nowrap width="20%" align="right" valign="middle" class = "GroupHead">&nbsp;
					<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:jsC1Window_Hide('<%=sC1Win%>')" type="button" value="<%=IIf(strContextType = "74", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99"), "Exit")%>" name="btnBack" /> &nbsp;
				</td>
			</tr>
            <tr>
				<td nowrap width="100%" colspan="3" align="left" valign="middle" class="BorderTop questext2">&nbsp;
				    <%
				        Data_Display()
                    %> 
				</td>
			</tr>
			<tr style="height:22" id ="trEnclosureType" name = "trEnclosureType" runat ="server">
				<td nowrap width="1%" align="left" valign="middle" class='questext2 Bold'> &nbsp;Type&nbsp;</td>
				<td nowrap colspan="2" width="99%" align="left" valign="middle" >&nbsp;
					<asp:DropDownList ID="cboEnclosureType" runat="server" Height="22" Width="98%" Font-Names="Verdana, Arial" Font-Size="XX-Small"></asp:DropDownList>
				</td>
			</tr>
            
            <%If strContextGroup = "E" AndAlso InStr("_01_02_", "_" & strContextType & "_") > 0 AndAlso blnViewPrivateEncl Then%>
            <tr style="height:22">
				<td nowrap width="1%" align="left" valign="middle" class='questext2 Bold'> 
                <input type='checkBox' id='chkIsPrivate' name='chkIsPrivate' />Is Private&nbsp;</td>
				<td nowrap colspan="2" width="99%" align="left" valign="middle" >&nbsp;					
				</td>
			</tr>
			<%End If %>

            <tr>
				<td nowrap width="100%" colspan="3" align="left" valign="middle" class="BorderTop questext2 Bold ElevenPX">&nbsp;
				    <%
				        'Response.Write(FrontObject.Uploadify_Create("udf_UploadMultipleFiles", IIf(strContextType = "74", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~116") & "...", "Upload File(s)..."), IIf(strContextType = "74", " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~117") & " ", " Upload ")))
				    %>
                    <input type="file" id="inp_UploadImage" name="inp_UploadImage" runat="server" class="InputButtonBorder XXSmall" onchange='CheckFilePath()' style="width:70px; height: 20px" />
                    <input type="submit" id="btnSaveSingleFile" name="btnSaveSingleFile" runat="server" style="width:0px; height: 0px; visibility:hidden;" />
				</td>
			</tr>
		</table>
	</form>
</body>
</html>
