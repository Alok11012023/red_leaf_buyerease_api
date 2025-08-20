<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.AgentCommissionTypeNav"
    CodeFile="AgentCommissionTypeNav.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEmployeeNav" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
        <script type="text/javascript" language="javascript">  
	   
	function EditAgentCommission(pRowID)
		{
			window.open("AgentCommissionTypeDetails.aspx?OptionID=<%=strOptionID%>&pRowID=" + pRowID + "&Search=<%=strSearchString%>");
		}
	function EditInventory(pRowID)
		{
			window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Inventory/OpeningStockEntry.aspx?OptionID=<%=strOptionID%>&pRowID=" + pRowID + "&Search=<%=strSearchString%>");
		}
    function Criteria()
	    {
		    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=025&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=btnSearchGo") ;
	    }
    function CheckAll()
		{
	        var I ;
		    if (document.Form1.chkname.length == undefined)
			    {
				    document.Form1.chkname.checked = document.Form1.chkAll.checked;
			    }
		    else
			    {
			    for (I=0;I<document.Form1.chkname.length;I++)
				    {
					    document.Form1.chkname(I).checked = document.Form1.chkAll.checked;
				    }
			    }
		}
    function CheckItemSelection(jConfirmMessage)
		{
		    var i, chkCount=0;
		    if (document.Form1.chkname == null) return false;
			if (document.Form1.chkname.length == null)
				    {
					    if (document.Form1.chkname.checked) chkCount += 1;
				    }
				else
				    {
			            for (i=0;i<document.Form1.chkname.length;i++)
				            {				
					            if (document.Form1.chkname[i].checked) chkCount += 1;
				            }	
				    }
	        if(chkCount < 1) 
	            {
	                alert('Select Items first');
	                return false;
	            }
			return ConfirmMessage(jConfirmMessage);
		}				
		
		function pload()
			{
             InitJS('AgentCommissionTypeNav', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
			}
        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="smCategory" runat="server">
    </asp:ScriptManager>
    <%
        Dim blnDelete, blnEnable, blnDisable As Boolean
        blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
        blnEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
        blnDisable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027")
    %>
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='9'>
                &nbsp;Agent Commission
            </td>
        </tr>
        <tr style="height: 24">
            <td nowrap colspan="4" align='left'>
                &nbsp;Search
                <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
                <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="Go" name="btnSearchGo" runat="server" />
                <!--<input id="ButtMore" class="InputButtonBorder XXSmall" style="width:90px;height:20px" type="button" value="Adv Search" name="ButtMore" onclick="javascript:Criteria()" />!-->
            </td>
            <td nowrap align='left'>
                &nbsp;<%=IIf(dtdtl.Rows.Count > 0, "Page ", "")%>&nbsp;
                <input type="hidden" id="hdSelectedPage" name="hdSelectedPage" value='<%= intSelectedPage %>' />
                <asp:Label ID="PageNo" runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Green"></asp:Label>&nbsp;
                <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="<" name="btnPageBack" runat="server" />
                <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value=">" name="btnPageNext" runat="server" />
                &nbsp;&nbsp;
            </td>
            <td colspan="4" nowrap align='right'>
                <%
                    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
                        Response.Write("<input id='btnAdd' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='EditAgentCommission(" & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnAdd'>&nbsp;")
                        
                        
					               
                    End If
                    'If CommonFxn.Getoption("401051") Then       
                    Response.Write("<input id='btnbck' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Exit' name='btnbck' onclick='javascript:Close()'/>")
                    'End If
                %>
            </td>
        </tr>
    </table>
    <%
        Dim intIncr, intEnable, intDisable, intLoop As Integer
        Dim intStartRow As Integer
        Dim strAnchorString, strSubAnchorString, strLastRowID, strValue, strValue1 As String
			    
        If Not IsNothing(dtDtl) Then
            If dtDtl.Rows.Count > 0 Then

                Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
                ''-------------Heading -------------------------------------
                Response.Write("<tr height='24'>")
                Response.Write("<td width='6%' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderRightSilver BorderTopSilver Bold XXSmall'>Sr.No</td>")
                Response.Write("<td width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Type Of Commission</td>")
                Response.Write("<td width='20%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Type of Commission Logic</td>")
              
                Response.Write("<td width='5%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Edit</td>")

                        
                If (blnDelete Or blnEnable Or blnDisable) And dtDtl.Rows.Count > 0 Then
                    Response.Write("<td width='1%' nowrap align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
                    If dtDtl.Rows.Count > 1 Then
                        Response.Write("<br><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='CheckAll()'>")
                    End If
                    Response.Write("</td>")
                End If
                Response.Write("</tr>")
                ''--------- End Heading --------------------------------------

                intIncr = 0 : strLastRowID = ""
                intStartRow = (intSelectedPage * intPageSize)
			            
                For intLoop = intStartRow To dtDtl.Rows.Count - 1
                    If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
			           
                    strAnchorString = "javascript:EditAgentCommission(" & Chr(34) & dtDtl.Rows(intLoop).Item("pRowID") & Chr(34) & ")"
    		                
                    Response.Write("<tr>")
			                
                    'Sr No.
                    Response.Write("<td class='BorderRight BorderBottomSilver'>")
                    Response.Write("<a  class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>")
                    Response.Write(dtDtl.Rows(intLoop).Item("Sr_No"))
                    Response.Write("</a>&nbsp;</td>")
					
                    'Agent Type
                    Response.Write("<td class='BorderLeft BorderBottomSilver'>")
                    Response.Write("<a  class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>")
                    Response.Write(dtDtl.Rows(intLoop).Item("Agent_Type"))
                    Response.Write("</a>&nbsp;</td>")

					        
                    'Agent Description
                    Response.Write("<td class='BorderLeft BorderBottomSilver'>")
                    Response.Write("<a  class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>")
                    Response.Write(dtDtl.Rows(intLoop).Item("AgentCommissionDescription"))
                    Response.Write("</a>&nbsp;</td>")
			        
			                
                    ' Edit
                    Response.Write("<td class='Bordermiddle BorderBottomSilver'>")
                    Response.Write("<a  class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>")
                    Response.Write("Edit")
                    Response.Write("</a>&nbsp;</td>")
			                
                    ' Remove Checkbox
                    If blnDelete Or blnEnable Or blnDisable Then
                        Response.Write("<td valign=top align=center class='BorderRightSilver BorderBottomSilver')>")
                        Response.Write("<input type='checkbox' id='chkname' name='chkname' value='" & dtDtl.Rows(intLoop).Item("pRowID") & "'>")
                        Response.Write("&nbsp;</td>")
                    End If
			                
                    Response.Write("</tr>")
                    strLastRowID = dtDtl.Rows(intLoop).Item("pRowID")

                    intIncr += 1
                    If dtDtl.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
                    If dtDtl.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1
                Next
                Response.Write("</table>")
                Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td class='BorderPageBottom' align=right valign=top>")
    %>
    <%If blnEnable And intDisable > 0 Then%>
    <input id='ButtEnable' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px'
        type='submit' value='Enable' name='ButtEnable' runat='server' />
    <%End If
        If blnDisable And intEnable > 0 Then%>
    <input id='ButtDisable' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px'
        type='submit' value='Disable' name='ButtDisable' runat='server' />
    <%End If
        If blnDelete And intIncr > 0 Then%>
    <input id='ButtRemove' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px'
        type='submit' value='Remove' name='ButtRemove' runat='server' />
    <%End If
        Response.Write("</td>")
        Response.Write("</tr>")
        Response.Write("</table>")
    End If
End If
    %>
    <input type='hidden' id='hdParam' name='hdParam' value='<%=strParamString%>' />
    <input type='hidden' id='hdParamText' name='hdParamText' value='<%=strParamText%>' />
    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True"
        OnEscPressedClose="True">
        <CaptionButtons>
            <CollapseExpandButton Visible="False"></CollapseExpandButton>
            <CloseButton Visible="True"></CloseButton>
            <Icon Visible="False"></Icon>
            <MaximizeButton Visible="False"></MaximizeButton>
            <MinimizeButton Visible="False"></MinimizeButton>
            <PinButton Visible="False"></PinButton>
            <ReloadButton Visible="False"></ReloadButton>
        </CaptionButtons>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
    </form>
    <script type="text/javascript" language="javascript">
        function Close() {
            window.close();
        }
    </script>
</body>
</html>
