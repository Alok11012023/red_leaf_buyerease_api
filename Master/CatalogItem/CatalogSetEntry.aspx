<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ItemSetEntry" CodeFile="CatalogSetEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCatalogSetEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
     <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
		<style> 
				A:link { COLOR: #466542; TEXT-DECORATION: none } 
				A:visited { COLOR: #466542; TEXT-DECORATION: none } 
				A:active { FONT-WEIGHT: bold; COLOR: #ef5518; TEXT-DECORATION: none } 
				A:hover { COLOR: #ef5518; TEXT-DECORATION: underline }
				.hintsClass	{text-align: center; font-family: Verdana, Arial, Helvetica;}
				.row {background: white;}
				.MultiListBoxItemMatrix { BEHAVIOR: url(Addon/ItemSetMatrix.htc) }
		</style>
    
	<style>.MultiListStyle { BEHAVIOR: url(StyleColor.htc) }	</style>	
</head>
	<body onload="pload()" leftMargin="0" topMargin="0" rightMargin="0" bottomMargin="0" >
    <div runat="server">
    <script language="javascript">  

		
	function RemoveColors()
		{
			if(document.Form1.btnUpdate != null);
				document.Form1.btnUpdate.click();
		}

	// ----------- Color & Fabric Details ----------------------------------------------
  //----Comments----------------------------------------------------------
	    function CommentDtlAdd(intCommAction)
			    {
				    var jCommType='';
    				if('<%=strpRowId%>'=='') CallSubmit();
				    else if(intCommAction=='30') CommentDtlEdit('',jCommType);
			    } 
			function CommentDtlEdit(strprowid, icomtype)
			    {
				    var iMode = 1;
				    window.open("Comment.aspx?GenTypeId=11&OptionID=<%=strOptionID%>&AssoID=<%=strpRowID%>&CommentType="+icomtype+"&Mode="+iMode+"&pRowID="+strprowid+"&NumVal=","Comment_Details","tollbars=no, status=yes, scroll=no, width=480, height=320");
			    }   
			    
	    //----------------------------------------------------------------------
	        function addMatrix()
			    {
				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/helps/ItemHelp.aspx?IdField=hdItemID&TextField=hdItem&CallingRef=<%=strOptionID%>|<%=strpRowID%>")
			    }	    
	   		function ItemMatrixaddthis()
			{
				
				<%
					response.write("tblItemMatrix.heading = '&nbsp;|SKU No.|Category|Sub Category|Product|Quantity" & Iif(intMode>0,"|Remove","") & "';" & vbnewline) 
					
					dim q as integer
					for q=0 to dtMatrix.Rows.count-1
						response.write("tblItemMatrix.addItem('|" & dtMatrix.rows(q).item("ItemNo") & "|" & replace(dtMatrix.rows(q).item("CatgDescr"),"'","''") & "|" & Replace( dtMatrix.rows(q).item("SubCategory"), "'", "&#39;") & "|" & dtMatrix.rows(q).item("Product") & "|" & format(dtMatrix.rows(q).item("Qty"),0) & "|0~" & dtMatrix.rows(q).item("pRowID") & "', '" & dtMatrix.rows(q).item("ItemID")  & "', " & intMode & ");" & vbnewline)
					next
				%>
				if(tblItemMatrix.records>0) tblItemMatrix.listIndex = 1;
			}
 		function ValidateItem()
				{
				if(IsBlank(document.Form1.hdItemID.value)) return;
				var ItemName=document.Form1.hdItem.value;
				var ItemDtl=document.Form1.hdItemID.value;

				var xyz, ii, curIdx, idtemp;
				var arrT = ItemName.split("|");
				for (ii=0;ii<tblItemMatrix.records;ii++)
				{
					if (tblItemMatrix.itemData(parseInt(ii)+1)==ItemDtl)
					{
						alert('You have already added this Item.Please check')
						tblItemMatrix.listIndex=parseInt(ii)+1;
						document.Form1.hdItemID.value="";
						document.Form1.hdItem.value="";
						return 
					}
				}
				
				tblItemMatrix.addItem('|'+strTrans(arrT[0],String.fromCharCode(251),'"')+'|'+strTrans(arrT[1],String.fromCharCode(251),'"')+'|'+strTrans(arrT[2],String.fromCharCode(251),'"')+'|'+strTrans(arrT[3],String.fromCharCode(251),'"')+'|0|0',ItemDtl)
				document.Form1.hdItemID.value="";
				document.Form1.hdItem.value="";

			}
	function Validations()
				{
					var i,objQty,objFirst;
					var objChk;
					if (tblItemMatrix.records==0 )
					{
						alert('Please define Items in this set')
						return false	
					}
					objQty=document.Form1.txtQty;
					objChk=document.Form1.chkRemove;
					if (objQty.length==undefined )
					{
						if((objQty.value==0 || objQty.value=='') && objChk.checked==false)
						{
							alert('Please define Qty of Item in this set')
							objQty.focus()
							return false		
						}
					}
					else
					{
						for(i=0;i<objQty.length;i++)
						{
							if((objQty[i].value==0 || objQty[i].value=='') && objChk[i].checked==false)
							{
								alert('Please define Qty of Item in this set')
								objQty[i].focus()
								return false
							}		
						}
					}
					if (objQty.length==undefined )
					{
						if(objChk.checked==true)
						{
							alert('Atleast one Item should be there in set')
							objQty.focus()
							return false		
						}
					}
					else
					{
						for(i=0;i<objQty.length;i++)
						{
							if(objChk[i].checked==false)
							{
								return true
							}		
						}
						alert('Atleast one Item should be there in set')
						return false
					}
				}
			

	function EditGenDef(jGenID)
			{
				<%
					if CommonFxn.User.ContactType > 0 Then Response.Write("return;" & vbnewline)
				%>
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
				return;
			}

	// ----------- Color & Fabric Details ----------------------------------------------

	function CallSubmit()
		{
			if(IsBlank(document.Form1.txtItemNo.value) )
			{
				alert('Please specify SKU No.');
				document.Form1.txtItemNo.focus();
				return false;
			}	
            if(document.frames != null)
					{
						if(document.frames.idEnclfram != null && document.frames.idEnclfram.document.Form1 != null && document.frames.idEnclfram.document.Form1.btnUpdate != null)
							document.frames.idEnclfram.document.Form1.btnUpdate.click();
					}	
            if(document.frames != null)
					{
						if(document.frames.idudpframe != null && document.frames.idudpframe.document.Form1 != null && document.frames.idudpframe.document.Form1.btnUpdate != null)
							document.frames.idudpframe.document.Form1.btnUpdate.click();
					}
				//Save Mandatory Enclosures idMandatoryEnclfram
				if(document.frames != null)
					{
						if(document.frames.idMandatoryEnclfram != null && document.frames.idMandatoryEnclfram.document.Form1 != null && document.frames.idMandatoryEnclfram.document.Form1.btnUpdate != null)
							document.frames.idMandatoryEnclfram.document.Form1.btnUpdate.click();
					}	
				
												
		}

	function Back()
		{
			if(document.Form1.btnbck.value != 'Home') window.close();
					else parent.location="<%=CommonFxn.GMainPage%>";
		}

	function pload()
		{
			if(window.opener == null) document.Form1.btnbck.value = 'Home'
				else document.Form1.btnbck.value = 'Exit';

				if(<%=intSaveSuccess%> > 0 && window.opener != null && window.opener.document.Form1 != null)
					{
						if(window.opener.document.Form1.hdLoadStyleID != null)
								window.opener.document.Form1.hdLoadStyleID.value = "<%=strpRowID%>";
						
						if(window.opener.document.Form1.btnPageGo != null && <%=intSaveSuccess%> == 7 )
								{
									window.opener.document.Form1.btnPageGo.click();
								}
							else
								{
									if(window.opener.document.Form1.btnSearchGo != null)
										{
											window.opener.document.Form1.btnSearchGo.click();
										}
								}
					}
				
				<%
					If intSaveSuccess = 7 Then Response.Write("window.close();" & vbnewline)
					''Response.Write("document.Form1." & Iif(Trim(strpRowID) = "","txtStyle","txtStyleDescr") & ".focus();" & vbnewline)
				%>

				//if(<%=intSaveSuccess%>==1) alert("Style details has been saved");

				<%
                    If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(900, screen.availHeight - 20, true); " & vbNewLine)
                    End If
				%>
		}	
	</script>
    </div>
		<form id="Form1" onsubmit="return CallSubmit()" method="post" runat="server">
	<%	    If Not dtHdr Is Nothing Then
	        If dtHdr.Rows.Count > 0 Then
	        %>
		<TABLE cellSpacing="0" cellPadding="2" width="100%" border="0">
			<TR class="GroupHead" height="22">
				<td noWrap align="left" colspan=3><A name="Top">&nbsp;<%=Trim(dsProd.Tables(0).Rows(0).Item("MainDescr"))%> Details</a>&nbsp;</td>
				<TD noWrap align="right">
					<INPUT id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:Back()" type="button" value="Exit" TabIndex='76'>&nbsp;
				</td>
			</TR>
    		<tr>    
					<td align="left" valign="top" colspan="2" class="BorderLeft BorderBottom">&nbsp;
					    <%if dtHdr.Rows(0).Item("pRowID") <> "" Then %>
						    <a href="#Comment" class="AncHomePage XXSmall" id="Comment1">Comments</a>
						        <font>|</font>
						    <a href="#MEnclosure"  class="AncHomePage XXSmall" id="A3">Mandatory Enclosure(s)</a>
						        <font>|</font>
						    <a href="#Enclosure"  class="AncHomePage XXSmall" id="Enclosure1">Enclosures</a>
						        <font>|</font>
						    <a href="#UDPs"  class="AncHomePage XXSmall" id="UDPs1">UDPs</a>
					    <%End if%>
					</td>
				    <td noWrap align="left" class="BorderLeft BorderBottom">
					    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
				    </td>
				    <TD noWrap align="right" class="BorderRight BorderBottom">
					    <INPUT id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type= "submit" value="Save" runat="server" TabIndex='71'>
					    <input type="submit" id="btnCopy" class="InputButtonBorder XXSmall" value='Copy' runat='server' NAME="BtnCopy">
					    <input type="submit" id="btnApprove" class="InputButtonBorder XXSmall" value='Approve' runat='server' NAME="btnApprove">
					    <input type="submit" id="btnRework" class="InputButtonBorder XXSmall" value='Rework' runat='server' NAME="btnRework">
				    </td>
			</TR>	
            <TR>
				    <td class="BorderLeft BorderRight BorderBottom">&nbsp;SKU No.<sup>*</sup>&nbsp;</td>
				    <td class="BorderRight BorderBottom">
					    <%Response.Write("<input id='txtItemNo' name='txtItemNo' type='text' maxlength='50' value='" & Trim(Replace(dtHdr.Rows(0).Item("ItemNo"), "'", "&#39;")) & "' " & IIf(dtHdr.Rows(0).Item("Status") = 3, " readonly ", "") & " class='InputNoBorder' TabIndex='1'>")%>
				    </td>
				    <td class="BorderRight BorderBottom">
    				    <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "035" & Chr(34) & ")'>Product</a>", "Product")%></td>
				    <td class="BorderRight BorderBottom">
					    <%Response.Write("<input id='txtProd' name='txtProd' type='text' value='" & Trim(dsProd.Tables(0).Rows(0).Item("MainDescr")) & "' readonly class='InputNoBorder' TabIndex='2'>")%>
				    </td>
			</TR>
    		<TR>
				    <td class="BorderRight BorderBottom">
    				    <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "015" & Chr(34) & ")'>Category</a>", "Category")%></td>
				    <td class="BorderRight BorderBottom">	
					    <asp:DropDownList id="cboCatg"  runat="server" TabIndex='2'></asp:DropDownList>
				    </td>
				    <td class="BorderRight BorderBottom" nowrap>
				    <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "020" & Chr(34) & ")'>Sub Category</a>", "Sub Category")%></td>
				    <td class="BorderRight BorderBottom">
					    <asp:DropDownList id="cboSCatg"  runat="server" TabIndex='3'></asp:DropDownList>
				    </td>
			  </TR>
	          <TR>
				    <td class="BorderLeft BorderRight BorderBottom" valign=top>&nbsp;Description&nbsp;</td>
				    <td class="BorderRight BorderBottom" colspan="5">
				    	<TEXTAREA id='txtStyleDescr' name='txtStyleDescr' TabIndex='4' rows='5' cols='75' onblur='javascript:CheckTextAreaLength(this,500)' <%=iif(dtHdr.Rows(0).Item("Status") = 3," readOnly ", "")%>><%=dtHdr.Rows(0).Item("ItemDescr")%></TEXTAREA>
				    </td>
		      </TR>
			<!--------------------------------------------------->
		</TABLE>
			<!-----------------Item Matrix Detail------------------------------->
			<table cellpadding="0" cellspacing="0" border="0" width="100%">
				<tr class="GroupHead">
					<td nowrap colspan="4">
						<a name="Matrix">Item Matrix Detail(s)</a>
					</td>
					<td nowrap align="right">
						<%if intmode <> 0 then%>
							<input type="button" value="Add" class="InputButtonBorder XXSmall" style="width: 60px;height: 20px" id="btnAddMatrix" name="btnAddMatrix" onclick="addMatrix()">
						<%end if%>
						&nbsp;&nbsp;&nbsp;<a href="#Top">
							Top </a>
					</td>
				</tr>
				<tr>
					<td colspan="5" nowrap>
						<TABLE CLASS="MultiListBoxItemMatrix" name="tblItemMatrix" ID="tblItemMatrix" onload="ItemMatrixaddthis()" onSelect="SelectItemMatrix()" WIDTH="100%"  font="Arial" cellpadding="2" cellspacing="0" border="1">
						</TABLE>
					
					</td>
				</tr>
				<tr>
					<td nowrap colspan="6" style="Border-Top:#466542 thin solid">&nbsp;</td>
				</tr>
			</table>		
	<table cellspacing="0" cellpadding="1" width="100%" border="0">
			<!--====================== Enclouser ========================================-->
			<%if dtHdr.Rows(0).Item("pRowID") <> "" Then %>
				<tr class="GroupHead" height="20">
					<td nowrap align="left"  colspan="7">&nbsp;
				   	         <a id ="A1" class="GroupHead AncHomePage" href="#Top">Comment(s)</a>
				   	</td>
				</tr>
				<%
				    Dim strValue As String
			   If Trim(strpRowID) <> "" Then
				Response.Write("<TABLE cellSpacing='0' cellPadding='0' width='100%' border='0'>")
				Response.Write("<TR>")

				Response.Write("<td nowrap align='left' class='BorderLeft BorderRight BorderBottom'><A name='ancComment'>")
				        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
				         "/Comment/CommentNav.aspx?OptionID=" & strOptionID & "&ContextID=" & strpRowID & "&ContextType=11&Mode=" & intMode & "&ParentID=1"
				Response.Write("<iframe id='idfram' name='idfram' src='" & strValue & "' scrolling='yes' height='245' width='100%' frameBorder='no'></iframe>")
				Response.Write("</td>")
				' ----------------------------------------------------------------
				response.write("</tr>")
			    Response.Write("</TABLE>")
				End If%>
                <tr>
					<td colspan="7" class='BorderBigSepBottom'>&nbsp;</td>
				</tr>	
				<%End If%>
			</table>				
  			<!--=====================================================================-->											
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
			<!--====================== Enclouser ========================================-->
			<%if dtHdr.Rows(0).Item("pRowID") <> "" Then %>
				<tr class="GroupHead" height="20">
					<td nowrap align="left"  colspan="3">&nbsp;
				   	         <a id ="Enclosure" class="GroupHead AncHomePage" href="#Top">Enclosure(s)</a>
				   	</td>
				</tr>
			</table>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">	
				<%
				    Dim strValue1 As String
				    If Trim(strpRowID) <> "" Then
				        Response.Write("<TABLE cellSpacing='0' cellPadding='0' width='100%' border='0'>")
				        Response.Write("<TR>")

				        Response.Write("<td nowrap align='left' class='BorderLeft BorderRight BorderBottom'><A name='ancComment'>")
				        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
				                             "/Enclosures/EnclNav.aspx?OptionID=" & strOptionID & "&ContextID=" & strpRowID & "&ContextType=11 &Mode=" & intMode & "&ParentID=1"
				        Response.Write("<iframe id='idEnclfram' name='idEnclfram' src='" & strValue1 & "' scrolling='yes' height='245' width='100%' frameBorder='no'></iframe>")
				        Response.Write("</td>")
				        ' ----------------------------------------------------------------
				        Response.Write("</tr>")
				        Response.Write("</TABLE>")
				    End If
				End If%>
			    <tr>
					<td colspan="7" class='BorderBigSepBottom'>&nbsp;</td>
				</tr>	
			</table>
  				<!--====================== UDPs =========================================-->
	            <!--================Mandatory Enclouser =================================-->
  			<table cellspacing="0" cellpadding="1" width="100%" border="0">
			<%if dtHdr.Rows(0).Item("pRowID") <> "" Then %>
				<%--<tr class="GroupHead" height="20">
					<td nowrap align="left" colspan="7">&nbsp;Enclosure(s)</td>
				</tr>--%>
				<tr class="GroupHead" height="20">
					<td nowrap align="left"  colspan="3">&nbsp;
				   	         <a id ="#MEnclosure" class="GroupHead AncHomePage" href="#Top">Mandatory Enclosure(s)</a>
				   	</td>
				</tr>
			</table>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">	
				<%
				    Dim strValue4 As String
				    If Trim(strpRowID) <> "" Then
				        Response.Write("<TABLE cellSpacing='0' cellPadding='0' width='100%' border='0'>")
				        Response.Write("<TR>")
				        Response.Write("<td nowrap align='left' class='BorderLeft BorderRight BorderBottom'><A name='ancComment'>")
				        strValue4 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
				                      "/Enclosures/MandatoryEnclNav.aspx?OptionID=" & strOptionID & "&ContextID=" & strpRowID & "&ContextType=11&Mode=" & intMode & "&IsMandatory=1&ParentID=1"
				        Response.Write("<iframe id='idMandatoryEnclfram' name='idMandatoryEnclfram' src='" & strValue4 & "' scrolling='yes' height='245' width='100%' frameBorder='no'></iframe>")
				        Response.Write("</td>")
				        ' ----------------------------------------------------------------
				        Response.Write("</tr>")
				        Response.Write("</TABLE>")
				    End If%>
			    <tr>
					<td colspan="7" class='BorderBigSepBottom'>&nbsp;</td>
				</tr>	
				<%End If%>
			</table>
			
  			<!--=====================================================================-->		  			    
	    <table cellspacing="0" cellpadding="1" width="100%" border="0">
			<!--====================== Enclouser ========================================-->
				<%if dtHdr.Rows(0).Item("pRowID") <> "" Then %>
				<tr class="GroupHead" height="20">
					<td nowrap align="left"  colspan="3">&nbsp;
				   	         <a id ="UDPs" class="GroupHead AncHomePage" href="#Top">User Defined Parameter(s)</a>
				   	</td>
				</tr>
			</table>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<%
				    Dim strValue2 As String
			   If Trim(strpRowID) <> "" Then
				Response.Write("<TABLE cellSpacing='0' cellPadding='0' width='100%' border='0'>")
				Response.Write("<TR>")

				Response.Write("<td nowrap align='left' class='BorderLeft BorderRight BorderBottom'><A name='ancComment'>")
				        strValue2 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
				                      "/UDPs/UDPEntry.aspx?OptionID=" & strOptionID & "&ContextID=" & strpRowID & "&ContextType=11&Mode=" & intMode & "&ParentID=1"
				        Response.Write("<iframe id='idudpframe' name='idudpframe' src='" & strValue2 & "' scrolling='yes' height='245' width='100%' frameBorder='no'></iframe>")
				Response.Write("</td>")
				' ----------------------------------------------------------------
				response.write("</tr>")
				    End If
				End If%>
			    </TABLE>
			        <!--=====================================================-->
	            <!--=== Style Footer ===========================================================================->
		<TABLE cellSpacing="0" cellPadding="0" width="100%" border="0">
    			<tr><td colspan="6" class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td></tr>
				<tr><td>
				<input type=hidden id=hdDtlID name=hdDtlID>
				<input type="hidden" name="hdItemID"> 
				<input type="text" style="WIDTH: 0px; HEIGHT: 0px" name="hdItem" onfocus="ValidateItem()">
				<input type=hidden id=hdStyleRowID name=hdStyleRowID value='<%=strpRowID%>'>
				<input type="hidden" name="hdDoNotSaveColor">
			</td></tr>
		</TABLE>			    
	<%	   	End If
	        End if%>	

    </form>
  </body>
</html>
