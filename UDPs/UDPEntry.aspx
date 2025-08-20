<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UDPEntry" CodeFile="UDPEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrUDPEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
    <div runat="server">
    <script language="javascript">  
        function EditGenDef(jGenID,jMainID)
			{
			   
				<%
					if CommonFxn.User.ContactType > 0 Then Response.Write("return;" & vbnewline)
				%>
				    window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jMainID+"&pRowID=&GenTypeID=05&OptionID=301085000","_blank","toolbars=no, scrollbars, status=no, width=600, height=400");
				    return;
			}
		function UpdateClick()
		    {
		        <%if intParentID = 0 then  %>
					document.Form1.btnUpdate.click();
				<%End If%>    	
		    }	
	    function Close()
		    {
			    window.close(); 
		    }
	    function pLoad()
	    {
            <%
	            If intParentID = 0 AND Not Page.IsPostBack Then
        	        Response.Write("   jsSetWindowPosition(850, 450, true);" & vbNewLine)
	            End If
            %>
	    }    
		</script>
    </div>
	<body onload="pLoad()" leftMargin="0" topMargin="0" rightMargin="0" bottomMargin="0">
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<%if intParentID = 0 then %>
					<tr class='GroupHead' height='20' width="100%" >
						<td colspan="6">&nbsp;User Defined Parameter(s)<%=Iif(Trim(strContextString)="",""," for " & Trim(strContextString))%></td>
						<td align="right">
							<input id="btnClose" class="InputTopButton" onclick="javascript:Close()" type="button" value="Exit" name="btnClose" />&nbsp;
						</td>
					</tr>
				<%End if %>
				
				    <tr>
				        <td colspan="6" class="BorderBottom">&nbsp;
				            <% If lblErrorMsg.Visible Then %>
			                    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			                <%End If %>    
			            </td>
			            <td align="right" class="BorderRight BorderBottom" nowrap>&nbsp;
			            <%if intParentID = 0 then  %>
			                <%if intmode <> 0 then %>
			                    <input type="button"  name="btnShowUpdate" id="btnShowUpdate" value="Update" class="InputButtonBorder XXSmall" onclick="UpdateClick()" style="WIDTH: 60px; HEIGHT: 20px" />&nbsp;
			                <%End If %> 
			            <%End If %>      
			            </td>    
					</tr>
			    
			    
			</table>
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
			    <%
			        Dim i, intCount, iColSpan, iCount As Integer
			        intCount = 0 : iColSpan = 1 : iCount = dtDtl.Rows.Count
			        For i = 0 To dtDtl.Rows.Count - 1

			            If iCount = 1 Then iColSpan = 3
			            If (intCount Mod 2) = 0 Then Response.Write("<tr>")
			            
			            Response.Write("<td width='100px' class='BorderBottom BorderRight' >&nbsp;" & dtDtl.Rows(i).Item("UDPDescr") & "")
			            'Response.Write("" & dtDtl.Rows(i).Item("UDPDescr") & "")
			            Response.Write("<input type='hidden' name='hdUDPID' id='hdUDPID' value='" & dtDtl.Rows(i).Item("pGenRowID") & "'>")
			            Response.Write("<input type='hidden' name='hdpRowID' id='hdpRowID' value='" & dtDtl.Rows(i).Item("pRowID") & "'>")
			            Response.Write("</td>")
			            Response.Write("<td noWrap width='325px' class='BorderBottom BorderRight' colspan='" & iColSpan & "'>&nbsp;")
			            Response.Write("<input id='txtUDP' name='txtUDP' type='text' maxLength='50' value='" & Replace(dtDtl.Rows(i).Item("UDPValue"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readOnly ") & " class='InputNoBorder questext2' style='width:99%' >")
			            Response.Write("</td>")
				        
			            intCount += 1
			            iCount -= 1
			            If (intCount Mod 2) = 0 Then Response.Write("</tr>")
				        
			        Next
		            Response.Write("<tr><td colspan='4' align='left' valign='bottom' noWrap>&nbsp;")
		            Response.Write("<A class=""AncHomePage XXSmall"" href=javascript:EditGenDef(" & Chr(34) & "310" & Chr(34) & "," & Chr(34) & strContextType & Chr(34) & ")>In case, you find the above columns insufficient, click here to add more fields (items)</a>")
		            Response.Write("</td></tr>")
			    %>
			</table>
			<input type="button" name="btnUpdate" id="btnUpdate" value="Update" runat="server" style="Width: 60px; Height: 20px" />
			<input type="hidden" name="hdUDPID" id="hdUDPID" />
		</form>
	</body>
</HTML>
