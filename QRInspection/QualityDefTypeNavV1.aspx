<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.QualityDefTypeNavV1" CodeFile="QualityDefTypeNavV1.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrQualityDefTypeNavV1" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link  id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" leftmargin="0" rightmargin="0" topmargin="0">
    <div runat="server" >
    <script type="text/javascript" language="javascript">  
        
		function OpenForm(oMode, jRowID)
			{
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/QRInspection/QualityDefType.aspx?OptionID=<%=strOptionID%>&intmode="+oMode+"&pRowID="+jRowID+"");
			}

     	function checkAll(objCheck, Value2Set)
		{
			var I ;		
			if (objCheck.length == undefined)
					objCheck.checked = Value2Set;
			else					
				for (I=0; I < objCheck.length; I++)
					objCheck(I).checked = Value2Set;
		}

    function CheckQDSelection(jConfirmMessage)
		    {
		        var i, chkCount=0;
		        if (document.Form1.chkRemAdd == null) return false;
			    if (document.Form1.chkRemAdd.length == null)
				        {
					        if (document.Form1.chkRemAdd.checked) chkCount += 1;
				        }
				    else
				        {
			                for (i=0;i<document.Form1.chkRemAdd.length;i++)
				                {				
					                if (document.Form1.chkRemAdd[i].checked) chkCount += 1;
				                }	
				        }
	            if(chkCount < 1) 
	                {
	                    alert('Select Quality Defects first');
	                    return false;
	                }
			    return ConfirmMessage(jConfirmMessage);
		    }		

		function back()
			{
				window.close();
			}

    	function pload()
			{
             InitJS('QualityDefTypeNavV1', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
			    <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write("   jsShowRemoveList('" & FrontObject.FixJSText(Trim(strRemoveStatus)) & "');" & vbNewLine)
                    End If
                %>
			}
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>

			<%
	  			Dim blnDelRight, blnEnableRight, blnDisableRight as Boolean
				blnDelRight	 = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "021")
				blnEnableRight  = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "026")
				blnDisableRight = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "027")
			%>
			<table cellspacing='0' cellpadding='1' width="100%" border="0">
                <tr class='GroupHead' height='22'>
					<td colspan="3" style="height: 22px">Quality Defects</td>
					<td nowrap align="right">&nbsp;
						<%if intOpenMode <> 1 then%>
							<input id="btnbck" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnbck" />
						<%End if%>
						&nbsp;
					</td>
				</tr>
				
				<tr height="24">
					<td noWrap align="left" width="1%">&nbsp;Search&nbsp;</td> 
					<td>
						<input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						<input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					</td>
                    <td noWrap align='left'>&nbsp;<%=IIf(dtQuality.Rows.Count > 0, "Page ", "")%>&nbsp;
                        <input type="hidden" id="hdSelectedPage" name="hdSelectedPage" value='<%= intSelectedPage %>' />
                        <asp:label id="PageNo" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Green"></asp:label>&nbsp;
                        <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="<" name="btnPageBack" runat="server" />
                        <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value=">" name="btnPageNext" runat="server" />
                        &nbsp;&nbsp;
                    </td>
					<td align='right'>
						<%
						If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then 
						    Response.Write("&nbsp;<input id='btnAdd' class='InputButtonBorder XXSmall'onclick='OpenForm(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnAdd' style='WIDTH: 60px; HEIGHT: 20px'  tabindex='44'>")
						 End If
						%>
					&nbsp;</td>
				</tr>
			</table>

			<%
			    Dim intIncr, intEnable, intDisable, intLoop As Integer
			    Dim strAnchorString As String
			    
			    If Not IsNothing(DtQuality) Then
		        
		            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
		            
		            ''-------------Heading -------------------------------------
		            Response.Write("<tr height='5'>")
			        Response.Write("<td width='49%' class='silver BorderLeftWhite questions Bold XXSmall'>Product</td>")
			        Response.Write("<td width='49%' class='silver BorderLeftWhite questions Bold XXSmall'>Customer</td>")
		            If blnEnableRight Or blnDisableRight Or blnDelRight Then
			            Response.Write("<td width='2%' valign=middle align=center class='silver BorderLeftWhite questions Bold XXSmall'>Select")
		                If DtQuality.Rows.Count > 1 Then
			                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
		                End If
		                Response.Write("</td>")
		            End If
		            Response.Write("</tr>")

	                intIncr = 0 : intDisable = 0 : intEnable = 0
	                  Dim intStartRow As Integer
                      intStartRow = (intSelectedPage * intPageSize)
          
		            For intloop = intStartRow  To DtQuality.Rows.Count - 1
		             If intloop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
	                    strAnchorString = "javascript:OpenForm(2," & Chr(34) & DtQuality.Rows(intLoop).Item("pRowID") & Chr(34) & ")"
	                    Response.Write("<tr>")
	                    Response.Write("<td class='BorderLeft BorderBottom' align=left valign=top><a class='AncHomePage' " & IIf(DtQuality.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & Trim(DtQuality.Rows(intLoop).Item("ProdDescr")) & "</A>&nbsp;</td>")
	                    Response.Write("<td class='BorderLeft BorderBottom' align=left valign=top><a class='AncHomePage' href='" & strAnchorString & "'>" & Trim(DtQuality.Rows(intLoop).Item("DisplayName")) & "</A>&nbsp;</td>")
	                    If blnEnableRight Or blnDisableRight Or blnDelRight Then
	                        Response.Write("<td valign=top align=center class='BorderLeft BorderRight BorderTop BorderBottom'>")
	                        Response.Write("<input type=checkbox id=chkRemAdd name=chkRemAdd value='" & DtQuality.Rows(intLoop).Item("pRowID") & "|" & Trim(DtQuality.Rows(intLoop).Item("ProdDescr"))  & " - " & Trim(DtQuality.Rows(intLoop).Item("DisplayName")) & "'>")
	                        Response.Write("</td>")
	                    End If
	                    Response.Write("</tr>")
	                    intIncr += 1
	                    If DtQuality.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
	                    If DtQuality.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1
	                    If intIncr = intPageSize Then Exit For
		            Next
		        End If
		        Response.Write("<tr>")
		        Response.Write("<td colSpan='12' align=right valign=top>")
			%> 
			    <%if blnEnableRight And intDisable > 0 then%>
				    <input id='ButtEnable' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Enable' name='ButtEnable' runat='server' />
			    <%end if
			    if blnDisableRight and intEnable > 0 then%>
				    <input id='ButtDisable' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Disable' name='ButtDisable' runat='server' />
			    <%end if
			    If blnDelRight And intIncr > 0 then%>
				    <input id='ButtRemove' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Remove' name='ButtRemove' runat='server' />
			    <%end if
			    %>
	        <%
	        	Response.Write("</td>")
	            Response.Write("</tr>")
                Response.Write("</table>")
			%>

			<!---------------------------------------------------------->
			<input id="hdQDRowID" type="hidden" name="hdQDRowID" />
            
            <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="False" 
                OnEscPressedClose="True" ControlBox="false">
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->

		</form>
	</body>
</html>
