<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.RateNav" CodeFile="RateNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrRateNav" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-left:0; margin-right:0; margin-top:0; margin-top:0">
    <div runat="server">
    <script language="javascript">  
   
       	function Home()
			{
				parent.location="<%=CommonFxn.GMainPage%>";
			}
		function back()
			{
				window.close();
			}
	    function EditGenDef(jGenID)
			{
				<%
					if CommonFxn.User.ContactType > 0 Then Response.Write("return;" & vbnewline)
				%>
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
				return;
			}			
		function OpenForm(oMode, jRowID)
			{
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=<%=strOptionID%>&intmode="+oMode+"&pRowID="+jRowID+"");
			        
			}
	    function OpenStyleEntry(jMode, pRowID)
		    {
    		    <%If Not DtMaterial is Nothing then
			    if DtMaterial.rows.count > 0 then%>
			            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=<%=strOptionID%>&intmode="+jMode+"&pRowID="+pRowID+"");
		            <%end if
				    end if%>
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
		function removechk()
		{
			if (document.Form1.chkRemAdd.length == undefined)
				{
					if (document.Form1.chkRemAdd.checked) 
							return true;
				}

			var I ;		
			for (I=0;I<document.Form1.chkRemAdd.length;I++)
				{				
					if (document.Form1.chkRemAdd(I).checked) 
							return true;							
				}	
			return false;
		}
    	function pload()
			{
             InitJS('RateNav', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
			}
        </script>
    </div>
    <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>
        <form id="Form1" method="post" runat="server">
			<%
	  			Dim blnDelRight, blnEnableRight, blnDisableRight as Boolean
				blnDelRight	= CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "021")
				blnEnableRight = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "026")
				blnDisableRight = blnEnableRight
			%>
			<table cellSpacing="0" cellPadding="1" width="100%" border="0">
                <tr class="GroupHead" height="22" >
					<td colspan="3" style="height: 22px">Production Route Master</td>
					<td nowrap align="right">&nbsp;
						<%if intOpenMode <> 1 then%>
							<input id="btnbck" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnbck" />
						<%End if%>
						&nbsp;
					</td>
				</tr>
				<tr height="24">
					<td noWrap align="left">&nbsp;Search</td> 
					<td>
						<input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						<input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					</td>
                    <td noWrap align='left'>&nbsp;<%=IIf(dtMaterial.Rows.Count > 0, "Page ", "")%>&nbsp;
                        <input type="hidden" id="hdSelectedPage" name="hdSelectedPage" value='<%= intSelectedPage %>' />
                        <asp:label id="PageNo" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Green"></asp:label>&nbsp;
                        <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="<" name="btnPageBack" runat="server" />
                        <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value=">" name="btnPageNext" runat="server" />
                        &nbsp;&nbsp;
                    </td>
					<td align='right'>&nbsp;
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
							    Response.Write("<input id='btnStyle' class='InputButtonBorder XXSmall'onclick='OpenForm(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnStyle' style='WIDTH: 60px; HEIGHT: 20px'  tabindex='44'>")
							 End If
						%>
					&nbsp;</td>
				</tr>
			</table>

			<%
			    Dim intIncr, intEnable, intDisable, intLoop As Integer
			     Dim intStartRow As Integer
			    Dim strAnchorString As String
			    ''-------------Heading -------------------------------------
			    If Not IsNothing(DtMaterial) Then
			        Response.Write("<table cellSpacing='0' cellPadding='1' width='100%' border='0'>")
			        Response.Write("<tr height='5'>")
			        Response.Write("<td class='silver AncHomePage XXSmall'>Production Route</td>")
			        Response.Write("<td class='silver BorderLeftWhite AncHomePage XXSmall'>Calender Days</td>")
			        Response.Write("<td class='silver BorderLeftWhite AncHomePage XXSmall'>Base Material</td>")
			        If blnEnableRight Or blnDisableRight Or blnDelRight Then
			            If DtMaterial.Rows.Count > 0 Then
			                Response.Write("<td valign=middle align=center class='silver BorderLeftWhite AncHomePage XXSmall'>Select")
			                Response.Write("<br><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
			            End If
			            Response.Write("</td>")
			        End If
			        Response.Write("</tr>")
			        If DtMaterial.Rows.Count > 0 Then
			            intIncr = 0
			            If Not IsNothing(DtMaterial) Then
			            
			              intStartRow = (intSelectedPage * intPageSize)
			            
                        For intLoop = intStartRow To DtMaterial.Rows.Count - 1
                             If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
			                    strAnchorString = "javascript:OpenStyleEntry(2," & Chr(34) & DtMaterial.Rows(intLoop).Item("pRowID") & Chr(34) & ")"
			                    Response.Write("<TR>")
			                    Response.Write("<td class='BorderLeft BorderRight BorderBottom' align=left valign=top><a class='AncHomePage' " & IIf(DtMaterial.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & Trim(DtMaterial.Rows(intLoop).Item("ProdRoute")) & "</A>&nbsp;</td>")
			                    Response.Write("<td class='BorderRight BorderBottom' align=right class='AncHomePage XXSmall'>&nbsp;" & DtMaterial.Rows(intLoop).Item("CalenderDays") & "</td>")
			                    Response.Write("<td class='BorderRight BorderBottom'  class='AncHomePage XXSmall'>&nbsp;" & Trim(DtMaterial.Rows(intLoop).Item("BaseDescr")) & "</td>")
			                    If blnEnableRight Or blnDisableRight Or blnDelRight Then
			                        Response.Write("<td valign=top align=center class='BorderRight BorderTop BorderBottom'>")
			                        Response.Write("<input type='checkbox' id='chkRemAdd' name='chkRemAdd' value='" & DtMaterial.Rows(intLoop).Item("pRowID") & "|" & DtMaterial.Rows(intLoop).Item("ProdRoute") & "'>")
			                        Response.Write("</td>")
			                    End If
			                    Response.Write("</tr>")
			                    intIncr += 1
			                    If DtMaterial.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
			                    If DtMaterial.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1
			                    If intIncr = intPageSize Then
			                        Exit For
			                    End If
			            Next
			        End If
			        Response.Write("<TR>")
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
			        End If
			    End If
					%>
	            </TABLE>
			<!---------------------------------------------------------->
				<input id="hdDtlID" type="hidden" name="hdDtlID" />
			<input type="text" name="hdDtl" id="hdDtl" style="WIDTH: 0px; HEIGHT: 0px" onfocus="ShowItem()" />
			<input id="hdMatID" type="hidden" name="hdMatID" />
			<input id="hdCatgID" type="hidden" name="hdMatID" />
			<input type="hidden" id="hdParam" name="hdParam" value='<%=strParamString%>' /> 

            <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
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
	</body>
</html>
