<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EDIXEntry_O_SMS.aspx.vb" Inherits="BuyerEaseBH.EDIXEntry_O_SMS" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdredixentryosms" runat="server">	
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
         <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		 <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
<form id="Form1" method="post" runat="server">    
	<table cellpadding="1" cellspacing="0" width="100%" border="0">

    <tr class='GroupHead' style="height:26">
	    <td nowrap align="left" colspan="10"><a id="Top" class='GroupHead'>&nbsp;<%=strSMSID%></a></td>
	    <td noWrap align="right" colspan="2" >
		    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
	    </td>
    </tr>
    <!-------BUTTONS------------------------------------------------------------------------>
    <tr style="height:26">
        <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">&nbsp;
	    </td>
	    <td nowrap colspan='10' align='right' class="BorderBottom BorderRight">            
		    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" name="btnProcess" id="btnProcess" value="Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" id="btnSkip" name="btnSkip" value="Skip" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>				   
	    </td>
    </tr>    
    <!-------SampleRefID, Descr, Brief Descr------------------------------------------------>
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Sample ID&nbsp;</td>
	    <td nowrap width="32%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtSampleRefID" name ="txtSampleRefID" value='<%=dtHdr.Rows(0).Item("SampleRefID") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>       
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Description&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		 <input type="text" id="txtDescr" name ="txtDescr" value='<%=dtHdr.Rows(0).Item("Descr") %>' class='InputNoBorder questions'  />
        </td> 
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Brief Description&nbsp;</td>
	    <td nowrap width="31%" class="BorderRight BorderBottom" colspan="3" >
		 <input type="text" id="txtBriefDescr" name ="txtBriefDescr" value='<%=dtHdr.Rows(0).Item("BriefDescr")%>' class='InputNoBorder questions'  />
        </td>        
    </tr>    
    <!----- Season, Color, Theme ----------------------------------------------------------->
    <tr>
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
        <a class="questions"  href="javascript:EditGenDef('010','','','')">
        &nbsp;Color&nbsp;</a></td>
        <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtColor" name ="txtColor" value='<%=dtHdr.Rows(0).Item("Color") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtColorMap" name ="txtColorMap" value='<%=dtHdr.Rows(0).Item("ColorMap") %>'  class='InputNoBorder questions'  />           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		    <input type='hidden' runat='server' value='' name='hdColorMap'  id='hdColorMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('252','hdColorMap','txtColorMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('007','','','')">
        &nbsp;Theme&nbsp;</a></td>
        <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtTheme" name ="txtTheme" value='<%=dtHdr.Rows(0).Item("Theme") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtThemeMap" name ="txtThemeMap" value='<%=dtHdr.Rows(0).Item("ThemeMap") %>'  class='InputNoBorder questions'  />           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		    <input type='hidden' runat='server' value='' name='hdThemeMap'  id='hdThemeMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('973','hdThemeMap','txtThemeMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>
        </td>

    </tr>
    <!-------Product, ProdCategory,Designer------------------------------------------------->
    <tr>      
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('035','','','')">
        &nbsp;Product&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtProduct" name ="txtProduct" value='<%=dtHdr.Rows(0).Item("Product") %>' readonly="readonly" class='InputNoBorder questions'  />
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
        <td nowrap width="1%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('015','','','')">
        &nbsp;Product Category&nbsp;</a></td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtProdCategory" name ="txtProdCategory" value='<%=dtHdr.Rows(0).Item("ProdCategory") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtProdCategoryMap" name ="txtProdCategoryMap" value='<%=dtHdr.Rows(0).Item("ProdCategoryMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		    <input type='hidden'  runat='server'  value='' name='hdProdCategoryMap'  id='hdProdCategoryMap'  /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('30','hdProdCategoryMap','txtProdCategory','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>       
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">
        &nbsp;Designer&nbsp;</td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtDesigner" name ="txtDesigner" value='<%=dtHdr.Rows(0).Item("Designer") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtDesignerMap" name ="txtDesignerMap" value='<%=dtHdr.Rows(0).Item("DesignerMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		    <input type='hidden'  runat='server'  value='' name='hdDesignerMap'  id='hdDesignerMap' /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdDesignerMap','txtDesignerMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>       
        </td>
    </tr> 
    <!-----ProductManager, Stylist---------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">
        &nbsp;Product Manager&nbsp;</td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtProductManager" name ="txtProductManager" value='<%=dtHdr.Rows(0).Item("ProductManager") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtProductManagerMap" name ="txtProductManagerMap" value='<%=dtHdr.Rows(0).Item("ProductManagerMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		    <input type='hidden'  runat='server'  value='' name='hdProductManagerMap'  id='hdProductManagerMap' /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdProductManagerMap','txtProductManagerMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>       
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">
        &nbsp;Stylist&nbsp;</td>
	    <td nowrap width="15%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtStylist" name ="txtStylist" value='<%=dtHdr.Rows(0).Item("Stylist") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="15%" class="BorderBottom" >
            <input type="text" id="txtStylistMap" name ="txtStylistMap" value='<%=dtHdr.Rows(0).Item("StylistMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">
		    <input type='hidden'  runat='server'  value='' name='hdStylistMap'  id='hdStylistMap' /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdStylistMap','txtStylistMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>       
        </td>                     
        <td nowrap width="33%" class="BorderLeft BorderRight BorderBottom"  valign="middle" colspan="4">&nbsp;</td>                   
    </tr>    
    <tr><td class='NinePX' colspan='12'>&nbsp;</td></tr>
    </table>
     <table cellspacing='0' cellpadding='1' width='100%' border='0'>
        <tr class='silver' style='height:22'> 
          <td class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomWhite Bold ElevenPX'>&nbsp;Demandes Detail(s)</td>
        </tr>
        <tr>
          <td>
             <asp:Panel ID="pnlSubGrid" runat="server" ScrollBars="Auto">  
                <% FillDmndSubGrid()%>
             </asp:Panel>
          </td>
         </tr>
          <tr class='silver' style='height:22'> 
          <td class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomWhite Bold ElevenPX'>&nbsp;Receptions & Remises Detail(s)</td>
        </tr>
        <tr>
          <td>
             <asp:Panel ID="Panel1" runat="server" ScrollBars="Auto">  
                <% FillRptSubGrid()%>
             </asp:Panel>
          </td>
         </tr>
     </table>
 </form>
</body>
</html>
