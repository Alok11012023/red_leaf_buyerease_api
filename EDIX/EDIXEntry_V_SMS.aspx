<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EDIXEntry_V_SMS.aspx.vb" Inherits="BuyerEaseBH.EDIXEntry_V_SMS" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEdixentryvsms" runat="server">	
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
<form id="Form1" method="post" runat="server">    
	<table cellpadding="1" cellspacing="0" width="100%" border="0">

    <tr class='GroupHead' style="height:26">
	    <td nowrap align="left" colspan="7"><a id="Top" class='GroupHead'>&nbsp;<%=strIntroCode%></a></td>
	    <td noWrap align="right" >
		    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
	    </td>
    </tr>
    <!-------BUTTONS------------------------------------------------------------------------------>
    <tr style="height:26">
        <td align="left" valign="top" class="BorderLeft BorderBottom">&nbsp;
	    </td>
	    <td nowrap colspan='7' align='right' class="BorderBottom BorderRight">            
		    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" name="btnProcess" id="btnProcess" value="Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='192'/>
		    <input type="submit" id="btnSkip" name="btnSkip" value="Skip" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>				   
	    </td>
    </tr>  
    <!------ ID, S.O.Code------------------------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;ID&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtIntroCodeItmMst" name ="txtIntroCodeItmMst" value='<%=dtHdr.Rows(0).Item("ID") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>      
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;S.O. Code&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="Text3" name ="txtIntroCodeColor" value='<%=dtHdr.Rows(0).Item("SO_Code") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>       
    </tr> 
    
    <!------  Artical Code,Article Descr---------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Article No&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtIntroCodeColor" name ="txtIntroCodeColor" value='<%=dtHdr.Rows(0).Item("Article_No") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>   
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Article&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" >
		    <input type="text" id="txtArticle" name ="txtArticle" value='<%=dtHdr.Rows(0).Item("ArticleDescr") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>   
    </tr>

    <!-----Supplier,Type-------------------------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Supplier&nbsp;</td>
	    <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtSupplier" name ="txtSupplier" value='<%=dtHdr.Rows(0).Item("Supplier") %>' readonly="readonly" class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23%" class="BorderBottom" >
            <input type="text" id="txtSupplierMap" name ="txtSupplierMap" value='<%=dtHdr.Rows(0).Item("SupplierMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" align="right" valign="middle" >	
        <input type='hidden'  runat='server'  value='' name='hdSupplierMap'  id='hdSupplierMap'  /> 
         <% 
            If blnEdit Then
                 Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdSupplierMap','txtSupplierMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
            End If
         %>	 	   
        </td>

        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('338','','','')">
        &nbsp;Type&nbsp;</a></td>
	    <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtType" name ="txtType" value='<%=dtHdr.Rows(0).Item("SampleType") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23%" class="BorderBottom" >
            <input type="text" id="txtTypeMap" name ="txtTypeMap" value='<%=dtHdr.Rows(0).Item("SampleTypeMap") %>'  class='InputNoBorder questions'  />
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle" align="right" >	
        <input type='hidden'  runat='server'  value='' name='hdTypeMap'  id='hdTypeMap'  /> 
             <% 
                 If blnEdit Then
                     ' Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('154','hdTypeMap','txtTypeMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>	 	   
        </td>

    </tr>
     
    <!----- AgeGroup, Season --------------------------------------------------------------------->
    <tr>
	    <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('027','','','')">
        &nbsp;Age Group&nbsp;</a></td>
	    <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtAge" name ="txtAge" value='<%=dtHdr.Rows(0).Item("AgeGroup") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23%" class="BorderBottom" >
            <input type="text" id="txtAgeMap" name ="txtAgeMap" value='<%=dtHdr.Rows(0).Item("AgeGroupMap") %>'  class='InputNoBorder questions'  />          
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle" align="right" >
		      <input type='hidden'  runat='server' value='' name='hdAgeMap'  id='hdAgeMap'  /> 
             <% 
                 If blnEdit Then
                     Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('977','hdAgeMap','txtAgeMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                 End If
             %>
        </td>

        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('005','','','')">
        &nbsp;Season&nbsp;</a></td>
	    <td nowrap width="23%" class="BorderRight BorderBottom" >
		    <input type="text" id="txtSeason" name ="txtSeason" value='<%=dtHdr.Rows(0).Item("Season") %>' readonly="readonly"  class='InputNoBorder questions'  />
	    </td>
        <td nowrap width="23" class="BorderBottom" >
            <input type="text" id="txtSeasonMap" name ="txtSeasonMap" value='<%=dtHdr.Rows(0).Item("SeasonMap") %>'  class='InputNoBorder questions'  />           
	    </td>
	    <td nowrap width="2%" class="BorderRight BorderBottom questions" align="right" valign="middle">
		    <input type='hidden' runat='server' value='' name='hdSeasonMap'  id='hdSeasonMap'  /> 
            <% 
		    If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('24','hdSeasonMap','txtSeasonMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
		    End If
            %>
        </td>        
    </tr>

    <!---- Product, Quantity---------------------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
        <a class="questions"  href="javascript:EditGenDef('035','','','')">
        &nbsp;Product&nbsp;</a></td>
        <td nowrap width="23" class="BorderRight BorderBottom" >
        <input type="text" id="txtProduct" name ="txtProduct" value='<%=dtHdr.Rows(0).Item("Product") %>' readonly="readonly"  class='InputNoBorder questions'  />
        </td>
        <td nowrap width="23" class="BorderBottom" >
        <input type="text" id="txtProductMap" name ="txtProductMap" value='<%=dtHdr.Rows(0).Item("ProductMap") %>'  class='InputNoBorder questions'  />
        </td>
        <td nowrap width="2%" class="BorderRight BorderBottom questions" align="right"  valign="middle">
        <input type='hidden'  runat='server'  value='' name='hdProductMap'  id='hdProductMap'  /> 
            <% 
                If blnEdit Then
                    Response.Write("<IMG style='CURSOR: pointer' onclick=" + Chr(34) + "OpenSourceHelp('25','hdProductMap','txtProductMap','')" + Chr(34) + " alt='Map' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgHelp' name='imgHelp'/> &nbsp;")
                End If
            %>
        </td>  
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Quantity&nbsp;</td>
	    <td nowrap width="48" class="BorderRight BorderBottom" colspan="3" align="right" >
		    <input type="text" id="txtQty" name ="txtQty"  value='<%=dtHdr.Rows(0).Item("Qty") %>'  class='InputNoBorder questions'  readonly="readonly" />
	    </td>
    </tr>

    <!----- Qty Received, Qty Open---------------------------------------------------------------->
    <tr>
        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Quantity Received&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" align="right">
		    <input type="text" id="txtQty_Received" name ="txtQty_Received" value='<%=dtHdr.Rows(0).Item("Qty_Received") %>' class='InputNoBorder questions'  readonly="readonly" />
	    </td>        
        <td nowrap width="2%" class="BorderRight BorderBottom questions ElevenPX" valign="middle">&nbsp;Quantity Open&nbsp;</td>
	    <td nowrap width="48%" class="BorderRight BorderBottom" colspan="3" align="right" >
		    <input type="text" id="txtQty_Open" name ="txtQty_Open" value='<%=dtHdr.Rows(0).Item("Qty_Open") %>' class='InputNoBorder questions'   readonly="readonly"/>
	    </td>
    </tr>
   
    <tr><td class='NinePX' colspan='8'>&nbsp;</td></tr>
    </table>
   
 </form>
</body>
</html>
