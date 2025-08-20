<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EDIXEntry_O_PR.aspx.vb" Inherits="BuyerEaseBH.EDIXEntry_O_PR" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEdixentryopr" runat="server">	
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
<form id="Form1" method="post" runat="server">    
	<table cellpadding="1" cellspacing="0" width="100%" border="0">
    <tr class='GroupHead' style="height:26">
	    <td nowrap align="left" colspan="10"><a id="Top" class='GroupHead'>&nbsp;<%=strIntroCode%></a></td>
	    <td noWrap align="right" colspan="2">
		    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
	    </td>
    </tr>
    <!-------BUTTONS----------------------------------------------------------------------------->
    <tr style="height:26">
        <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">&nbsp;
	    </td>
	    <td nowrap colspan='10' align='right' class="BorderBottom BorderRight">            
		    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" name="btnProcess" id="btnProcess" value="Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" id="btnSkip" name="btnSkip" value="Skip" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>				   
	    </td>
    </tr>
    
    <!----- IntroCode-ItemMst,ItemMstSizePack,ItemMstColor--------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Intro Code&nbsp;</td>
	    <td nowrap width="32%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtIntroCodeItmMst" name ="txtIntroCodeItmMst" value='<%=dtHdr.Rows(0).Item("IntroCodeItmMst") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Color Intro Code&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtIntroCodeColor" name ="txtIntroCodeColor" value='<%=dtHdr.Rows(0).Item("IntroCodeColor") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Size Pack Intro Code&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtIntroCodeSizePack" name ="txtIntroCodeSizePack" value='<%=dtHdr.Rows(0).Item("IntroCodeSizePack") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
    </tr> 

    <!----- Factory,Buyer,Supplier--------------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('ASSOHDR','02','','')">
        &nbsp;Factory&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtFactory" name ="txtFactory" value='<%=dtHdr.Rows(0).Item("Factory") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtFactoryMap" name ="txtFactoryMap" value='<%=dtHdr.Rows(0).Item("FactoryMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdFactoryMap'  id='hdFactoryMap' /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('209','hdFactoryMap','txtFactoryMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>		   
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Buyer&nbsp;</td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtBuyer" name ="txtBuyer" value='<%=dtHdr.Rows(0).Item("Buyer") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtBuyerMap" name ="txtBuyerMap" value='<%=dtHdr.Rows(0).Item("BuyerMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdBuyerMap'  id='hdBuyerMap'  /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdBuyerMap','txtBuyerMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>	 
        </td>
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
        <input type='hidden' runat = 'server' value='' name='hdSupplierMap'  id='hdSupplierMap'  /> 
        <% 
            If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('209','hdSupplierMap','txtSupplierMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
        %>	 	   
        </td>
    </tr> 

    <!----- Color, Season, Size Group ----------------------------------------------------------->
    <tr>
	    <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('010','','','')">
        &nbsp;Color&nbsp;</a>
        </td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtColor" name ="txtColor" value='<%=dtHdr.Rows(0).Item("Color") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtColorMap" name ="txtColorMap" value='<%=dtHdr.Rows(0).Item("ColorMap") %>'  class='InputNoBorder questions'  />          
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdColorMap'  id='hdColorMap'  /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('252','hdColorMap','txtColorMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('005','','','')">
        &nbsp;Season&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtSeason" name ="txtSeason" value='<%=dtHdr.Rows(0).Item("Season") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtSeasonMap" name ="txtSeasonMap" value='<%=dtHdr.Rows(0).Item("SeasonMap") %>'  class='InputNoBorder questions'  />
           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdSeasonMap'  id='hdSeasonMap'  /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('24','hdSeasonMap','txtSeasonMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('025','','','')">
         &nbsp;Size Group&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtSizeGroup" name ="txtSizeGroup" value='<%=dtHdr.Rows(0).Item("SizeGroup") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtSizeGroupMap" name ="txtSizeGroupMap" value='<%=dtHdr.Rows(0).Item("SizeGroupMap") %>'  class='InputNoBorder questions'  />            
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">	
        <input type='hidden' runat = 'server' value='' name='hdSizeGroupMap'  id='hdSizeGroupMap'  /> 
        <% 
            If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('257','hdSizeGroupMap','txtSizeGroupMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
        %>	   
        </td>
    </tr>
    
    <!----- Theme, Product , Product Sub Category ----------------------------------------------->
    <tr>
	    <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('007','','','')">
        &nbsp;Theme&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtTheme" name ="txtTheme" value='<%=dtHdr.Rows(0).Item("Theme") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtThemeMap" name ="txtThemeMap" value='<%=dtHdr.Rows(0).Item("ThemeMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdThemeMap'  id='hdThemeMap'  /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('973','hdThemeMap','txtThemeMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('035','','','')">
        &nbsp;Product&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtProduct" name ="txtProduct" value='<%=dtHdr.Rows(0).Item("Product") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtProductMap" name ="txtProductMap" value='<%=dtHdr.Rows(0).Item("ProductMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdProductMap'  id='hdProductMap'  /> 
        <% 
            If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('25','hdProductMap','txtProductMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
        %>
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('020','','','')">
         &nbsp;Product Sub Category&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtProdSubCategory" name ="txtProdSubCategory" value='<%=dtHdr.Rows(0).Item("ProdSubCategory") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtProdSubCategoryMap" name ="txtProdSubCategoryMap" value='<%=dtHdr.Rows(0).Item("ProdSubCategoryMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
        <input type='hidden' runat = 'server' value='' name='hdProdSubCategoryMap'  id='hdProdSubCategoryMap'  /> 
        <% 
            If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('200','hdProdSubCategoryMap','txtProdSubCategoryMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
        %>		   
        </td>
    </tr>  
    
    <!----- Classification, Composition , Collection--------------------------------------------->
    <tr>
	    <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('012','','','')">
        &nbsp;Classification&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtClassification" name ="txtClassification" value='<%=dtHdr.Rows(0).Item("Classification") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtClassificationMap" name ="txtClassificationMap" value='<%=dtHdr.Rows(0).Item("ClassificationMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdClassificationMap'  id='hdClassificationMap'  /> 
        <% 
            If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('974','hdClassificationMap','txtClassificationMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
        %>	
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('130','','','')">
        &nbsp;Composition&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtComposition" name ="txtComposition" value='<%=dtHdr.Rows(0).Item("Composition") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtCompositionMap" name ="txtCompositionMap" value='<%=dtHdr.Rows(0).Item("CompositionMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdCompositionMap'  id='hdCompositionMap'  /> 
        <% 
            If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('237','hdCompositionMap','txtCompositionMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
        %>	
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('475','','','')">
         &nbsp;Collection&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtCollection" name ="txtCollection" value='<%=dtHdr.Rows(0).Item("Collection") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtCollectionMap" name ="txtCollectionMap" value='<%=dtHdr.Rows(0).Item("CollectionMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">	
        <input type='hidden' runat = 'server' value='' name='hdCollectionMap'  id='hdCollectionMap'  /> 
        <% 
            If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('954','hdCollectionMap','txtCollectionMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
        %>		   
        </td>
    </tr>  
    
    <!----- Brand, Function , Fabrication Procedure --------------------------------------------->
    <tr>
	    <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('022','','','')">
        &nbsp;Brand&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtBrand" name ="txtBrand" value='<%=dtHdr.Rows(0).Item("Brand") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtBrandMap" name ="txtBrandMap" value='<%=dtHdr.Rows(0).Item("BrandMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdBrandMap'  id='hdBrandMap'  /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('975','hdBrandMap','txtBrandMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>	
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('026','','','')">
        &nbsp;Function&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtFunction" name ="txtFunction" value='<%=dtHdr.Rows(0).Item("FunctionDs") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtFunctionMap" name ="txtFunctionMap" value='<%=dtHdr.Rows(0).Item("FunctionDsMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdFunctionMap'  id='hdFunctionMap'  /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('976','hdFunctionMap','txtFunctionMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>	
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('027','','','')">
         &nbsp;Fabrication Procedure&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtFabProcedure" name ="txtFabProcedure" value='<%=dtHdr.Rows(0).Item("FabProcedure") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtFabProcedureMap" name ="txtFabProcedureMap" value='<%=dtHdr.Rows(0).Item("FabProcedureMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">	
        <input type='hidden' runat = 'server' value='' name='hdFabProcedureMap'  id='hdFabProcedureMap'  /> 
            <% 
            If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('977','hdFabProcedureMap','txtFabProcedureMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
            %>		   
        </td>
    </tr>      
    
    <!-----Ship Via, Port of Loading, Port of Discharge------------------------------------------>
    <tr>
	    <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('175','','','')">        
        &nbsp;Ship Via&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtShipVia" name ="txtShipVia" value='<%=dtHdr.Rows(0).Item("ShipVia") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtShipViaMap" name ="txtShipViaMap" value='<%=dtHdr.Rows(0).Item("ShipViaMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdShipViaMap'  id='hdShipViaMap'  /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('225','hdShipViaMap','txtShipViaMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>	
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('177','','','')">  
        &nbsp;Port of Loading&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtPortLoading" name ="txtPortLoading" value='<%=dtHdr.Rows(0).Item("PortLoading") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtPortLoadingMap" name ="txtPortLoadingMap" value='<%=dtHdr.Rows(0).Item("PortLoadingMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdPortLoadingMap'  id='hdPortLoadingMap'  /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('240','hdPortLoadingMap','txtPortLoadingMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>	
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('177','','','')">  
         &nbsp;Port of Discharge&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtPortDischarge" name ="txtPortDischarge" value='<%=dtHdr.Rows(0).Item("PortDischarge") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtPortDischargeMap" name ="txtPortDischargeMap" value='<%=dtHdr.Rows(0).Item("PortDischargeMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">	
        <input type='hidden' runat = 'server' value='' name='hdPortDischargeMap'  id='hdPortDischargeMap'  /> 
            <% 
            If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('240','hdPortDischargeMap','txtPortDischargeMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
            %>		   
        </td>
    </tr>  
        
    <!-----Origin, Transit,Product Manager------------------------------------------------------->
    <tr>
	    <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('185','','','')">  
        &nbsp;Origin&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtOrigin" name ="txtOrigin" value='<%=dtHdr.Rows(0).Item("Origin") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtOriginMap" name ="txtOriginMap" value='<%=dtHdr.Rows(0).Item("OriginMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		  <input type='hidden' runat = 'server' value='' name='hdOriginMap'  id='hdOriginMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('20','hdOriginMap','txtOriginMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>	
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Transit&nbsp;</td>
	    <td nowrap width="30%" class="BorderBottom" colspan="2">
		    <input type="text" id="txtTransit" name ="txtTransit" value='<%=dtHdr.Rows(0).Item("Transit") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>        
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		   &nbsp;
        </td>
         <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Product Manager&nbsp;</td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtProductManager" name ="txtProductManager" value='<%=dtHdr.Rows(0).Item("WC_ColorFastness") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtProductManagerMap" name ="txtProductManagerMap" value='<%=dtHdr.Rows(0).Item("WC_ColorFastnessMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdProductManagerMap'  id='hdProductManagerMap'  /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdProductManagerMap','txtProductManagerMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>	
        </td>
    </tr>      

    <!-----Designer, Washcare (Drying), Washcare (Washing)--------------------------------------->
    <tr>
	    <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">
        &nbsp;Designer&nbsp;</td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtDesigner" name ="txtDesigner" value='<%=dtHdr.Rows(0).Item("Designer") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtDesignerMap" name ="txtDesignerMap" value='<%=dtHdr.Rows(0).Item("DesignerMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdDesignerMap'  id='hdDesignerMap'  /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdDesignerMap','txtDesignerMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>	       
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('083','','','')">  
        &nbsp;Drying&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtDrying" name ="txtDrying" value='<%=dtHdr.Rows(0).Item("WC_Drying") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtDryingMap" name ="txtDryingMap" value='<%=dtHdr.Rows(0).Item("WC_DryingMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdDryingMap'  id='hdDryingMap'  /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('978','hdDryingMap','txtDryingMap','083')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>	
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('084','','','')">  
         &nbsp;Washing&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtWashing" name ="txtWashing" value='<%=dtHdr.Rows(0).Item("WC_Washing") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtWashingMap" name ="txtWashingMap" value='<%=dtHdr.Rows(0).Item("WC_WashingMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">	
        <input type='hidden' runat = 'server' value='' name='hdWashing'  id='hdWashing'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('978','hdWashing','txtWashing','084')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>		   
        </td>
    </tr>     
    
    <!-----Washcare (Color Fastness),Washcare (Cleaning),Washcare (Ironing)---------------------->
    <tr>
	    <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions" href="javascript:EditGenDef('086','','','')">  
        &nbsp;Color Fastness&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtColorFastness" name ="txtColorFastness" value='<%=dtHdr.Rows(0).Item("WC_ColorFastness") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtColorFastnessMap" name ="txtColorFastnessMap" value='<%=dtHdr.Rows(0).Item("WC_ColorFastnessMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdColorFastnessMap'  id='hdColorFastnessMap'  /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('978','hdColorFastnessMap','txtColorFastnessMap','086')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>	
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions" href="javascript:EditGenDef('087','','','')">  
        &nbsp;Cleaning&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtCleaning" name ="txtCleaning" value='<%=dtHdr.Rows(0).Item("WC_Cleaning") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtCleaningMap" name ="txtCleaningMap" value='<%=dtHdr.Rows(0).Item("WC_CleaningMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		<input type='hidden' runat = 'server' value='' name='hdCleaningMap'  id='hdCleaningMap'  /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('978','hdCleaningMap','txtCleaningMap','087')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>	
        </td>
         <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('088','','','')">  
         &nbsp;Ironing&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtIroning" name ="txtIroning" value='<%=dtHdr.Rows(0).Item("WC_Ironing") %>' readonly="readonly" class='InputNoBorder questions'  />
	    </td>
         <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtIroningMap" name ="txtIroningMap" value='<%=dtHdr.Rows(0).Item("WC_IroningMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">		
        <input type='hidden' runat = 'server' value='' name='hdIroningMap'  id='hdIroningMap'  /> 
        <% 
		    If blnEdit Then
                Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('978','hdIroningMap','txtIroningMap','088')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
        %>	
        </td>
    </tr>    

    <!-----SizePackStyleWise,HSCode,Description------------------------------------>
    <tr>
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Size Pack (Style Wise)&nbsp;</td>
	    <td nowrap width="32%" class="BorderRight BorderBottom" colspan="3" >
		   <input type="text" id="txtSizePackStyleWise" name ="txtSizePackStyleWise" value='<%=dtHdr.Rows(0).Item("SizePackStyleWise") %>' class='InputNoBorder questions'  />
        </td>      
       <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;H.S. Code&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		   <input type="text" id="txtHSCode" name ="txtHSCode" value='<%=dtHdr.Rows(0).Item("HSCode") %>' class='InputNoBorder questions'  />
        </td>
	    <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Description&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		   <input type="text" id="txtItemDescr" name ="txtItemDescr" value='<%=dtHdr.Rows(0).Item("ItemDescr") %>' class='InputNoBorder questions'  />
        </td>
      
    </tr>   
    <!---------------Brief Description------------------------------------------------------------->
    <tr>
      <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Brief Description&nbsp;</td>
	    <td nowrap width="99%" class="BorderRight BorderBottom" colspan="11">
		  <input type="text" id="txtItemDescrMap" name ="txtItemDescrMap" value='<%=dtHdr.Rows(0).Item("ItemBriefDescr") %>' class='InputNoBorder questions'  />
        </td>
    </tr>
    <tr><td class='NinePX' colspan='12'>&nbsp;<br /></td></tr>
    </table>                 
    <table cellspacing='0' cellpadding='1' width='100%' border='0'>
        <tr class='silver' style='height:22'> 
           <td class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomWhite Bold ElevenPX'>&nbsp;&nbsp;&nbsp;
            Item Details
           </td>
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
