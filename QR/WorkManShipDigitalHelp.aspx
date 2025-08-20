<%@ Page Language="VB" AutoEventWireup="false" CodeFile="WorkManShipDigitalHelp.aspx.vb" Inherits="BuyerEaseBH.WorkManShipDigitalHelp" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaster" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>

<body onload="pload()" style="margin: 0 0 0 0"> 
	<form id="Form1" method="post" runat="server">
		<table cellspacing="0" cellpadding="1" width="100%" border="0">
            <tr class='GroupHead' height="22">
                <td nowrap align='left' colspan='4'> &nbsp;<%= DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~303")%>&nbsp;</td>
                <td nowrap align="right">
                <input type="button" id="btnbck" name="btnbck" value="<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99")%>" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:jsC1Window_Hide('<%=sC1Win%>')"/>&nbsp;
                </td>
            </tr>
            <tr>
                <td colspan='4' valign='top' class='BorderLeft BorderBottom'>
	                <div style ='height:400px;overflow-y:auto;' >
	                <table name='WorkManShipDigitalHelp_Table' id='WorkManShipDigitalHelp_Table' width='100%' font='Arial' cellpadding='0' cellspacing='0' border='0' bordercolor='#e2e2e2'>
	                </table>
	                </div>
                </td>

                <td width="1%" nowrap valign="top" align="center" class="BorderLeft BorderRight BorderBottom">
	                <input type="button" disabled id="btnWorkManShipDigitalHelp_Shuffle_Top" name="btnWorkManShipDigitalHelp_Shuffle_Top" onclick='WorkManShipDigitalHelp_ShuffleRow(-100)' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39")%>'  class='InputButtonBorder XXSmall' style='width:50px' />
	                <span class="FourPX"><br /><br /></span>
	                <input type="button" disabled id="btnWorkManShipDigitalHelp_Shuffle_Up" name="btnWorkManShipDigitalHelp_Shuffle_Up" onclick='WorkManShipDigitalHelp_ShuffleRow(-1)' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~46")%>'  class='InputButtonBorder XXSmall' style='width:50px' />
	                <span class="FourPX"><br /><br /></span>
	                <input type="button" disabled id="btnWorkManShipDigitalHelp_Shuffle_Dn" name="btnWorkManShipDigitalHelp_Shuffle_Dn" onclick='WorkManShipDigitalHelp_ShuffleRow(1)' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~47")%>' class='InputButtonBorder XXSmall' style='width:50px' />
	                <span class="FourPX"><br /><br /></span>
	                <input type="button" disabled id="btnWorkManShipDigitalHelp_Shuffle_Last" name="btnWorkManShipDigitalHelp_Shuffle_Last" onclick='WorkManShipDigitalHelp_ShuffleRow(100)' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~48")%>' class='InputButtonBorder XXSmall' style='width:50px' />
	                <span class="FourPX"><br /><br /></span>
	                <input type="button" disabled id="btnWorkManShipDigitalHelp_Shuffle_MoveTo" name="btnWorkManShipDigitalHelp_Shuffle_MoveTo" onclick='WorkManShipDigitalHelp_ShuffleRow(0)' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~49")%>' class='InputButtonBorder XXSmall' style='width:80px' />
	                <span class="NinePX"><br /><br /></span>
					<input type="button" name="btnSave" id="btnSave" value="<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~10")%>" onclick="javascript:WorkManShipDigitalHelp_Save()" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 20px"/>
                </td>
            </tr>
			<tr><td colspan="5" class="BorderPageBottom silver XXSmall FourPX" height="20">&nbsp;</td></tr>
		</table>
     </form>
  </body>
</html>
