<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ColorHistory" CodeFile="ColorHistory.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrColorhistory" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pLoad()" style="0 0 0 0">
    <div runat="server">
    <script language="javascript">  
     /* 
        Comented By ashish on 15-oct08.
        Reason:Functions Not in Use  
        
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
		    }	*/
	    function Close()
		    {
			    window.close(); 
		    }
	    function pLoad()
	    {
	      
	           <%
                    If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(700, 450, true); " & vbNewLine)
			        End If
                %>
			
	    }    
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
					<tr class='GroupHead' height='20' width="100%" >
						<%
						    Dim strFormCaption
						    If Trim(strFormType) = "CH" Then
						        strFormCaption = "Color History " & IIf(strAssoName <> "", strAssoName, "")
						    Else
						        strFormCaption = "Status Change History "
						    End If
						%>
						<td colspan="6">&nbsp;<%=strFormCaption%>
						</td>
						<td align="right">
							<input id="btnClose" class="InputTopButton" onclick="javascript:Close()" type="button" value="Exit" name="btnClose" />&nbsp;
						</td>
					</tr>
            </table>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
            <%
			        Select Case Trim(strFormType)
			            Case "CH"
			                ShowColorHistory()
			            Case "ST"
			                ShowStatusChange()
			        End Select
			    %>	

    		</table>
			<input type="button" name="btnUpdate" id="btnUpdate" value="Update" runat="server" style="Width: 0px; Height: 0px" />
			<input type="hidden" id="hdUDPID" name="hdUDPID" />
		</form>
	</body>
</HTML>
