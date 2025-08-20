<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EDIXEntry_V_PO.aspx.vb" Inherits="BuyerEaseBH.EDIXEntry_V_PO" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEdixentryvpo" runat="server">	
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
<form id="Form1" method="post" runat="server">    
	<table cellpadding="1" cellspacing="0" width="100%" border="0">
    <tr class='GroupHead' style="height:26">
	    <td nowrap align="left" colspan="7"><a id="Top" class='GroupHead'>&nbsp;<%=strPoNo%></a></td>
	    <td noWrap align="right" >
		    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
	    </td>
    </tr>
    <!-------BUTTONS-------------------------------------------------------->
    <tr style="height:26">
        <td align="left" valign="top" class="BorderLeft BorderBottom">&nbsp;
	    </td>
	    <td nowrap colspan='7' align='right' class="BorderBottom BorderRight">            
		    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" name="btnProcess" id="btnProcess" value="Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" id="btnSkip" name="btnSkip" value="Skip" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>				   
	    </td>
    </tr>    
    <!----- Article, Item -------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">
        &nbsp;Buyer PO NO.&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtBuyerPoNo" name ="txtBuyerPoNo" value='<%=dtHdr.Rows(0).Item("Article") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Item&nbsp;</td>
	    <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtItem" name ="txtItem" value='<%=dtHdr.Rows(0).Item("Item") %>' readonly="readonly" class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23%" class="BorderBottom" >
            <input type="text" id="txtItemMap" name ="txtItemMap" value='<%=dtHdr.Rows(0).Item("ItemMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle" align="right">	
        <input type='hidden'  runat='server'  value='' name='hdItemMap'  id='hdItemMap'  /> 
        <% 
            If blnEdit Then
                'Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('','hdItemMap','txtItemMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
        %>	 	   
        </td>        
    </tr> 
    <!-----  Supplier, Season----------------------------------------------->
    <tr>      
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('ASSOHDR','02','','')">
        &nbsp;Supplier&nbsp;</a></td>
	    <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtSupplier" name ="txtSupplier" value='<%=dtHdr.Rows(0).Item("Supplier") %>' readonly="readonly" class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23%" class="BorderBottom" >
            <input type="text" id="txtSupplierMap" name ="txtSupplierMap" value='<%=dtHdr.Rows(0).Item("SupplierMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle" align="right">	
        <input type='hidden'  runat='server'  value='' name='hdSupplierMap'  id='hdSupplierMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('209','hdSupplierMap','txtSupplierMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>	 	   
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('005','','','')">
        &nbsp;Season&nbsp;</a></td>
	    <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtSeason" name ="txtSeason" value='<%=dtHdr.Rows(0).Item("Season") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23%" class="BorderBottom" >
            <input type="text" id="txtSeasonMap" name ="txtSeasonMap" value='<%=dtHdr.Rows(0).Item("SeasonMap") %>'  class='InputNoBorder questions'  />           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle" align="right">
		    <input type='hidden' runat='server' value='' name='hdSeasonMap'  id='hdSeasonMap'  /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('24','hdSeasonMap','txtSeasonMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>
        </td>
    </tr> 
    <!-----SupplierOrder, Loading Port-------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Supplier Order&nbsp;</td>
        <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtSupplierOrder" name ="txtSupplierOrder" value='<%=dtHdr.Rows(0).Item("SupplierOrder") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('177','','','')">
        &nbsp;Loading Port&nbsp;</a></td>
        <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtLoadingPort" name ="txtLoadingPort" value='<%=dtHdr.Rows(0).Item("LoadingPort") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23%" class="BorderBottom" >
            <input type="text" id="txtLoadingPortMap" name ="txtLoadingPortMap" value='<%=dtHdr.Rows(0).Item("LoadingPortMap") %>'  class='InputNoBorder questions'  />           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle" align="right">
		 <input type='hidden' runat='server' value='' name='hdLoadingPortMap'  id='hdLoadingPortMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('240','hdLoadingPortMap','txtLoadingPortMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>
        </td>
    </tr>
    <!-----Price Term, Payment Term----------------------------------------->
    <tr>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('165','','','')">
         &nbsp;Price Term&nbsp;</a></td>
        <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtPriceTerm" name ="txtPriceTerm" value='<%=dtHdr.Rows(0).Item("PriceTerm") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23%" class="BorderBottom" >
            <input type="text" id="txtPriceTermMap" name ="txtPriceTermMap" value='<%=dtHdr.Rows(0).Item("PriceTermMap") %>'  class='InputNoBorder questions'  />           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle" align="right">
		    <input type='hidden' runat='server' value='' name='hdPriceTermMap'  id='hdPriceTermMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('7','hdPriceTermMap','txtPriceTermMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('170','','','')">
         &nbsp;Payment Term&nbsp;</a></td>
        <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtPayTerm" name ="txtPayTerm" value='<%=dtHdr.Rows(0).Item("PaymentTerm") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23%" class="BorderBottom" >
            <input type="text" id="txtPayTermMap" name ="txtPayTermMap" value='<%=dtHdr.Rows(0).Item("PaymentTermMap") %>'  class='InputNoBorder questions'  />           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle" align="right">
		    <input type='hidden' runat='server' value='' name='hdPayTermMap'  id='hdPayTermMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('224','hdPayTermMap','txtPayTermMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>
        </td>
    </tr>
    <!-----   Shipment Date, Shipment ETA----------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Shipment Date&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" align="right" colspan="3" >
		    <input type="text" id="txtShipmentDate" name ="txtShipmentDate" value='<%=CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ShipmentDate"), intDtFormat) %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>   
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Shipment ETA&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" align="right" colspan="3" >
		    <input type="text" id="txtShipmentETA" name ="txtShipmentETA" value='<%=CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ShipmentETA"), intDtFormat) %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>                    
    </tr>
    <!----- CustomsDesc, Comment-------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Hand Over Date&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" >
		   <input type="text" id="txtCustomsDesc" name ="txtCustomsDesc" value='<%=dtHdr.Rows(0).Item("CustomsDesc") %>' class='InputNoBorder questions'  />
	    </td>   
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Ware House Date&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" >
		   <input type="text" id="txtComment" name ="txtComment" value='<%=dtHdr.Rows(0).Item("Comment") %>' class='InputNoBorder questions'  />
	    </td>             
    </tr>
    <tr><td class='NinePX' colspan='8'>&nbsp;</td></tr>
    </table>   
 </form>
</body>
</html>
