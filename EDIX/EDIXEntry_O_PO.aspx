<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EDIXEntry_O_PO.aspx.vb" Inherits="BuyerEaseBH.EDIXEntry_O_PO" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEdixopo" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
<form id="Form1" method="post" runat="server">    
	<table cellpadding="1" cellspacing="0" width="100%" border="0">

    <tr class='GroupHead' style="height:26">
	    <td nowrap align="left" colspan="10"><a id="Top" class='GroupHead'>&nbsp;<%=strPoNo%></a></td>
	    <td noWrap align="right" colspan="2">
		    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
	    </td>
    </tr>
    <!-------BUTTONS--------------------------------------------------------------------------------->
    <tr style="height:26">
        <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">&nbsp;
	    </td>
	    <td nowrap colspan='10' align='right' class="BorderBottom BorderRight">            
		    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" name="btnProcess" id="btnProcess" value="Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" id="btnSkip" name="btnSkip" value="Skip" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>				   
	    </td>
    </tr>    
    <!----- BuyerPoNo, Buyer PO Date, Order Type-------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom ElevenPX " valign="middle">&nbsp;Buyer PO NO.&nbsp;</td>
	    <td nowrap width="32%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtBuyerPoNo" name ="txtBuyerPoNo" value='<%=dtHdr.Rows(0).Item("BuyerPoNo") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>       
        <td nowrap width="2%" class="BorderRight BorderBottom ElevenPX" valign="middle">&nbsp;Buyer PO Date&nbsp;</td>
	    <td nowrap width="32%" class="BorderRight BorderBottom" colspan="3" >
		 <input type="text" id="txtBuyerPODate" name ="txtBuyerPODate" value='<%=CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODate"), intDtFormat) %>' class='InputNoBorder questions'  />
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('450','','','')">
         &nbsp;Order Type&nbsp;</a></td>
	     <td nowrap width="15%" class="BorderBottom">
		    <input type="text" id="txtOrder_Type" name ="txtOrder_Type" value='<%=dtHdr.Rows(0).Item("Order_Type") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>  
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtOrder_TypeMap" name ="txtOrder_TypeMap" value='<%=dtHdr.Rows(0).Item("Order_TypeMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">	
        <input type='hidden'  runat='server'  value='' name='hdOrder_TypeMap'  id='hdOrder_TypeMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('788','hdOrder_TypeMap','txtOrder_TypeMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>	 	   
        </td>          
    </tr> 
    <!-------Supplier, Manufacturer ,Master Barcode----------------------------------------------->
    <tr>      
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('ASSOHDR','02','','')">
        &nbsp;Supplier&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtSupplier" name ="txtSupplier" value='<%=dtHdr.Rows(0).Item("Supplier") %>' readonly="readonly" class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtSupplierMap" name ="txtSupplierMap" value='<%=dtHdr.Rows(0).Item("SupplierMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">	
        <input type='hidden'  runat='server'  value='' name='hdSupplierMap'  id='hdSupplierMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('209','hdSupplierMap','txtSupplierMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>	 	   
        </td>
        <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom questions" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('ASSOHDR','02','','')">
        &nbsp;Manufacturer&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtManufacturer" name ="txtManufacturer" value='<%=dtHdr.Rows(0).Item("Manufacturer") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtManufacturerMap" name ="txtManufacturerMap" value='<%=dtHdr.Rows(0).Item("ManufacturerMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		    <input type='hidden'  runat='server'  value='' name='hdManufacturerMap'  id='hdManufacturerMap'  /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('209','hdManufacturerMap','txtManufacturer','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>       
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Master Barcode&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtMasterBarcode" name ="txtMasterBarcode" value='<%=dtHdr.Rows(0).Item("MasterBarcode") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
    </tr> 
    <!----- Season, Size Pack, Currency ---------------------------------------------------------->
    <tr>
        <td nowrap width="1%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('005','','','')">
        &nbsp;Season&nbsp;
        </a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtSeason" name ="txtSeason" value='<%=dtHdr.Rows(0).Item("Season") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtSeasonMap" name ="txtSeasonMap" value='<%=dtHdr.Rows(0).Item("SeasonMap") %>'  class='InputNoBorder questions'  />
           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		      <input type='hidden' runat='server' value='' name='hdSeasonMap'  id='hdSeasonMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('24','hdSeasonMap','txtSeasonMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom  ElevenPX" valign="middle">
        &nbsp;Size Pack&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtSizePack" name ="txtSizePack" value='<%=dtHdr.Rows(0).Item("SizePackCode") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>

        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('180','','','')">
        &nbsp;Currency&nbsp;</a></td>
        <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtCurrency" name ="txtCurrency" value='<%=dtHdr.Rows(0).Item("Currency") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtCurrencyMap" name ="txtCurrencyMap" value='<%=dtHdr.Rows(0).Item("CurrencyMap") %>'  class='InputNoBorder questions'  />           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		    <input type='hidden' runat='server' value='' name='hdCurrencyMap'  id='hdCurrencyMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('6','hdCurrencyMap','txtCurrencyMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>
        </td>
    </tr>
     <!-----HandOverDate, WareHouseDate, InStoreDate---------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Hand Over Date&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		   <input type="text" id="txtHandOverDate" name ="txtHandOverDate" value='<%=CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HandOverDate"), intDtFormat) %>' class='InputNoBorder questions'  />
	    </td>   
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Ware House Date&nbsp;</td>
	    <td nowrap width="32%" class="BorderRight BorderBottom" colspan="3" >
		   <input type="text" id="txtWareHouseDate" name ="txtWareHouseDate" value='<%=CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("WareHouseDate"), intDtFormat) %>' class='InputNoBorder questions'  />
	    </td>              
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;In Store Date&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		   <input type="text" id="txtInStoreDate" name ="txtInStoreDate" value='<%=CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InStoreDate"), intDtFormat) %>' class='InputNoBorder questions'  />
	    </td>                   
    </tr>
    <!--------StyleColorRef, Price--------------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions  ElevenPX" valign="middle">&nbsp;Style Color Ref&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtStyleColorRef" name ="txtStyleColorRef" value='<%=dtHdr.Rows(0).Item("StyleColorRef") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>   
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions  ElevenPX" valign="middle">&nbsp;Price&nbsp;</td>
	    <td nowrap width="32%" class="BorderRight BorderBottom" align="right" colspan="3" >
		    <input type="text" id="txtPrice" name ="txtPrice" value='<%=dtHdr.Rows(0).Item("Price") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td> 
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions" valign="middle" colspan="4">&nbsp;</td>	                     
    </tr>  
    <tr><td class='NinePX' colspan='12'>&nbsp;</td></tr>
    </table>
     <table cellspacing='0' cellpadding='1' width='100%' border='0'>
        <tr class='silver' style='height:22'> 
          <td class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomWhite Bold ElevenPX'>&nbsp;Details</td>
        </tr>
        <tr>
          <td>
             <asp:Panel ID="pnlSubGrid" runat="server" ScrollBars="Auto" Height="300">  
                <% FillSubGrid()%>
             </asp:Panel>
          </td>
         </tr>
     </table>
 </form>
</body>
</html>
