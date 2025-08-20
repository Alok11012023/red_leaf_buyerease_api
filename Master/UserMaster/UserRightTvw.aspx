<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.UserRightTvw" CodeFile="UserRightTvw.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrUserRightTvw" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload='pload()' style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
		
		//************************** Treeview Parent-Child check behaviour ****************************//  
  function OnTreeClick(evt)
      {
           var src = window.event != window.undefined ? window.event.srcElement : evt.target;
           var isChkBoxClick = (src.tagName.toLowerCase() == "input" && src.type == "checkbox");
         
           if(!isChkBoxClick) return;
           var parentTable = GetParentByTagName("table", src);
           var nxtSibling = parentTable.nextSibling;
           if(nxtSibling && nxtSibling.nodeType == 1)//check if nxt sibling is not null & is an element node
               {
                   if(nxtSibling.tagName.toLowerCase() == "div") //if node has children
                       {
                           //check or uncheck children at all levels
                           CheckUncheckChildren(parentTable.nextSibling, src.checked);
                       }
               }
           //check or uncheck parents at all levels
           // CheckUncheckParents(src, src.checked);
      }
  function CheckUncheckChildren(childContainer, check)
      {
         var childChkBoxes = childContainer.getElementsByTagName("input");
         var childChkBoxCount = childChkBoxes.length;
         for(var i = 0; i < childChkBoxCount; i++)
            {
                childChkBoxes[i].checked = check;
            }
      }
  function CheckUncheckParents(srcChild, check)
      {
          var parentDiv = GetParentByTagName("div", srcChild);
          var parentNodeTable = parentDiv.previousSibling;
         
          if(!parentNodeTable) return;
          var checkUncheckSwitch;
          
          if(check) //checkbox checked
                {
                   var isAllSiblingsChecked = AreAllSiblingsChecked(srcChild);
                   if(isAllSiblingsChecked)
                       checkUncheckSwitch = true;
                   else   
                       return; //do not need to check parent if any(one or more) child not checked
                }
            else //checkbox unchecked
                {
                   checkUncheckSwitch = false;
                }
          
           var inpElemsInParentTable = parentNodeTable.getElementsByTagName("input");
           if(inpElemsInParentTable.length > 0)
               {
                   var parentNodeChkBox = inpElemsInParentTable[0];
                   parentNodeChkBox.checked = checkUncheckSwitch;
                   //do the same recursively
                   CheckUncheckParents(parentNodeChkBox, checkUncheckSwitch);
               }
      }
  function AreAllSiblingsChecked(chkBox)
      {
            var i;
            var parentDiv = GetParentByTagName("div", chkBox);
            var childCount = parentDiv.childNodes.length;
            for(i=0; i < childCount; i++) 
                {
                    if(parentDiv.childNodes[i].nodeType == 1) //check if the child node is an element node
                       {
                           if(parentDiv.childNodes[i].tagName.toLowerCase() == "table")
                               {
                                  var prevChkBox = parentDiv.childNodes[i].getElementsByTagName("input")[0];
                                 //if any of sibling nodes are not checked, return false
                                 if(!prevChkBox.checked)
                                     {
                                       return false;
                                     }
                               }
                       }
            }
            return true;
      }
  //utility function to get the container of an element by tagname
  function GetParentByTagName(parentTagName, childElementObj)
      {
         var parent = childElementObj.parentNode;
         while(parent.tagName.toLowerCase() != parentTagName.toLowerCase())
         {
            parent = parent.parentNode;
         }
       return parent;   
      }
  ///////////////////////////////////////////////////////////////////////////////////////		

		function closeme()
			{
				window.close();
			}
		function pload()
			{
			}
		
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table width="100%" border="0" cellspacing="0" cellpadding="2">
				<tr class="GroupHead" height="22">
					<td colspan="2" nowrap>&nbsp;User Rights&nbsp;</td>
					<td nowrap align="right">
						<input type="button" id="close" name="close" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="closeme()" />&nbsp;
					</td>
				</tr>
				
			<%
				If Trim(strContactName) <> "" Then
					Response.Write("<tr>")
					Response.Write("<td class='BorderLeft BorderRight BorderBottom' nowrap>&nbsp;" & strContactTypeName & "&nbsp;</td>")
			        Response.Write("<td class='BorderRight BorderBottom' colspan='2'>")
			        Response.Write("" & strContactName & "")
			        If Trim(strAssoContactName) <> "" Then Response.Write(" - " & strAssoContactName)
			        Response.Write("&nbsp;</td>")
					Response.Write("</tr>")
				End If
			%>
				<tr>
					<td class='BorderLeft BorderRight BorderBottom' nowrap width="2%">&nbsp;User Name&nbsp;</td>
					<td class='BorderBottom'><%=strUserName%>&nbsp;</td>
					<td class='BorderRight BorderBottom' nowrap align='right'>
						<input type="button" id="btnSave" name="btnSave" value="Update" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 22px" runat="server" />&nbsp;
					</td>
				</tr>
				<%If lblErrorMsg.Visible Then %>
				<tr>				
				    <td align="left" colspan='2' valign="top" class='BorderLeft BorderRight'>&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>	 
				<%End If%>
                <tr>
		            <td nowrap class='BorderLeft BorderRight BorderBottom' colspan='7'>
                        <asp:TreeView ID="tvTree" runat="server" ShowCheckBoxes="All"  Width="100%" ForeColor="black">
                        </asp:TreeView>
		            </td>
		        </tr>
			</table>
		</form>
	</body>
</html>
