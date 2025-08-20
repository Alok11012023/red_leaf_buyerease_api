<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EDIXEntry_V_PR.aspx.vb" Inherits="BuyerEaseBH.EDIXEntry_V_PR" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEdixentryvpr" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />	
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
<form id="Form1" method="post" runat="server">    
	<table cellpadding="1" cellspacing="0" width="100%" border="0">

    <tr class='GroupHead' height='26'>
	    <td nowrap align="left" colspan="10"><a id="Top" class='GroupHead'>&nbsp;<%=strIntroCode%></a></td>
	    <td noWrap align="right" colspan="2">
		    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
	    </td>
    </tr>
    <!-------BUTTONS--------------------------------------------------------------------------------->
    <tr height='26'>
        <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">&nbsp;
	    </td>
	    <td nowrap colspan='10' align='right' class="BorderBottom BorderRight">            
		    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" name="btnProcess" id="btnProcess" value="Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" id="btnSkip" name="btnSkip" value="Skip" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>				   
	    </td>
    </tr>    
    <!----- Article No,StyleID----------------------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Article No&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="5" >
		    <input type="text" id="txtIntroCodeItmMst" name ="txtIntroCodeItmMst" value='<%=dtHdr.Rows(0).Item("IntroCode") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Style ID&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="5" >
		    <input type="text" id="txtIntroCodeColor" name ="txtIntroCodeColor" value='<%=dtHdr.Rows(0).Item("StyleID") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>         
    </tr> 
    <!----- Customer,Supplier,Designer--------------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Customer&nbsp;</td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtCustomer" name ="txtCustomer" value='<%=dtHdr.Rows(0).Item("Customer") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtCustomerMap" name ="txtCustomerMap" value='<%=dtHdr.Rows(0).Item("CustomerMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		      <input type='hidden'  runat='server'  value='' name='hdCustomerMap'  id='hdCustomerMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdCustomerMap','txtCustomerMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>		   
        </td>
        
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Supplier&nbsp;</td>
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
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdSupplierMap','txtSupplierMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>	 	   
        </td>
        <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Designer&nbsp;</td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtDesigner" name ="txtDesigner" value='<%=dtHdr.Rows(0).Item("Designer") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtDesignerMap" name ="txtDesignerMap" value='<%=dtHdr.Rows(0).Item("DesignerMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		      <input type='hidden'  runat='server'  value='' name='hdDesignerMap'  id='hdDesignerMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdDesignerMap','txtDesignerMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>	
       
        </td>
    </tr> 
    <!----- Age Group(Fabrication), Season, Size Group ----------------------------------------------------------->
    <tr>
	    <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('027','','','')">
         &nbsp;Age Group&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtAge" name ="txtAge" value='<%=dtHdr.Rows(0).Item("AgeGroup") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtAgeMap" name ="txtAgeMap" value='<%=dtHdr.Rows(0).Item("AgeGroupMap") %>'  class='InputNoBorder questions'  />          
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		      <input type='hidden'  runat='server' value='' name='hdAgeMap'  id='hdAgeMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('977','hdAgeMap','txtAgeMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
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
		      <input type='hidden' runat='server' value='' name='hdSeasonMap'  id='hdSeasonMap'  /> 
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
          <input type='hidden' runat='server' value='' name='hdSizeGroupMap'  id='hdSizeGroupMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('257','hdSizeGroupMap','txtSizeGroupMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>	   
        </td>
    </tr>
    <!----- Theme, Brand,Collection(Classification)-------------------------------------------------->
    <tr>
        <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom questions" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('007','','','')">
        &nbsp;Theme&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtTheme" name ="txtTheme" value='<%=dtHdr.Rows(0).Item("Theme") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtThemeMap" name ="txtThemeMap" value='<%=dtHdr.Rows(0).Item("ThemeMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		      <input type='hidden'  runat='server'  value='' name='hdThemeMap'  id='hdThemeMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('973','hdThemeMap','txtThemeMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>
        </td>    
        <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom questions" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('022','','','')">
        &nbsp;Brand&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtBrand" name ="txtBrand" value='<%=dtHdr.Rows(0).Item("Brand") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtBrandMap" name ="txtBrandMap" value='<%=dtHdr.Rows(0).Item("BrandMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		     <input type='hidden'  runat='server'  value='' name='hdBrandMap'  id='hdBrandMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('975','hdBrandMap','txtBrandMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>	
        </td>
        
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('012','','','')">
        &nbsp;Collection&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtCollection" name ="txtCollection" value='<%=dtHdr.Rows(0).Item("Collection") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtCollectionMap" name ="txtCollectionMap" value='<%=dtHdr.Rows(0).Item("CollectionMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">	
        <input type='hidden'  runat='server'  value='' name='hdCollectionMap'  id='hdCollectionMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('974','hdCollectionMap','txtCollectionMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>		   
        </td>
    </tr>
    <!----- Fabric, Weight, Gage -------------------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('MM','02','','')">
        &nbsp;Fabric&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		  <input type="text" id="txtFabProcedure" name ="txtFabProcedure" value='<%=dtHdr.Rows(0).Item("Fabric") %>' readonly="readonly"  class='InputNoBorder questions'  />
	     </td>
        <td nowrap width="15%" class="BorderBottom" >
           <input type="text" id="txtFabProcedureMap" name ="txtFabProcedureMap" value='<%=dtHdr.Rows(0).Item("FabricMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">	
               <input type='hidden'  runat='server'  value='' name='hdFabProcedureMap'  id='hdFabProcedureMap'  /> 
                 <% 
                     If blnEdit Then
                         Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('MMH','hdFabProcedureMap','txtFabProcedureMap','02')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                     End If
                 %>		   
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Weight&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" align="right" colspan="3" >
		    <input type="text" id="txtWeight" name ="txtWeight"  align="right" value='<%=dtHdr.Rows(0).Item("Weight") %>' class='InputNoBorder questions'  />
	    </td>          
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle" >&nbsp;Gage&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" align="right">
		   <input type="text" id="txtGage" name ="txtGage"  align="right" value='<%=dtHdr.Rows(0).Item("Gage") %>' class='InputNoBorder questions'  />
	     </td>
    </tr>
    <!----- Product, Composition , Preferred Country------------------------------------------------->
    <tr>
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
        <input type='hidden'  runat='server'  value='' name='hdProductMap'  id='hdProductMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('25','hdProductMap','txtProductMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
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
        <input type='hidden'  runat='server'  value='' name='hdCompositionMap'  id='hdCompositionMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('237','hdCompositionMap','txtCompositionMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>	
        </td>
        <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('20','','','')">
        &nbsp;Preferred Country&nbsp;</a></td>
        <td nowrap width="15%" class="BorderRight BorderBottom" >
        <input type="text" id="txtPreCountry" name ="txtPreCountry" value='<%=dtHdr.Rows(0).Item("PreCountry") %>' readonly="readonly"  class='InputNoBorder questions'  />
        </td>
        <td nowrap width="15%" class="BorderBottom" >
        <input type="text" id="txtPreCountryMap" name ="txtPreCountryMap" value='<%=dtHdr.Rows(0).Item("PreCountryMap") %>'  class='InputNoBorder questions'  />
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
	        <input type='hidden'  runat='server'  value='' name='hdPreCountryMap'  id='hdPreCountryMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('20','hdPreCountryMap','txtPreCountryMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>	
        </td>
    </tr>     
    <!-----Texture(Function), Description,Brief Description---------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
         <a class="questions"  href="javascript:EditGenDef('026','','','')">
        &nbsp;Texture&nbsp;</a></td>
        <td nowrap width="15%" class="BorderRight BorderBottom" >
        <input type="text" id="txtTexture" name ="txtTexture" value='<%=dtHdr.Rows(0).Item("Texture") %>' readonly="readonly"  class='InputNoBorder questions'  />
        </td>
        <td nowrap width="15%" class="BorderBottom" >
        <input type="text" id="txtTextureMap" name ="txtTextureMap" value='<%=dtHdr.Rows(0).Item("TextureMap") %>'  class='InputNoBorder questions'  />
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
	    <input type='hidden'  runat='server'  value='' name='hdTextureMap'  id='hdTextureMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('976','hdTextureMap','txtTextureMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>	
        </td>  
	    <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Description&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		   <input type="text" id="txtItemDescr" name ="txtItemDescr" value='<%=dtHdr.Rows(0).Item("Descr") %>' class='InputNoBorder questions'  />
        </td>
        <td nowrap width="1%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Brief Description&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3">
		  <input type="text" id="txtItemDescrMap" name ="txtItemDescrMap" value='<%=dtHdr.Rows(0).Item("BriefDescr") %>' class='InputNoBorder questions'  />
        </td>
    </tr> 
    <tr><td class='NinePX' colspan='12'>&nbsp;</td></tr>
    </table>
     <table cellspacing='0' cellpadding='1' width='100%' border='0'>
        <tr class='silver' style='height:22'> 
          <td class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomWhite Bold ElevenPX'>&nbsp;Item Details</td>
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
