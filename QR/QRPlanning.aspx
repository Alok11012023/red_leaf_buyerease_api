<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.QRPlanning" CodeFile="QRPlanning.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrQRPlanning" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
</head>
<body onload="pload()" style="margin-bottom:0px;margin-top:0px;margin-left:0px;margin-right:0px;">
<div runat="server" >
<script language="javascript">

        function pload()
			{
             InitJS('QRPlanning', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');

		        <%
                    If Trim(strRemoveStatus) <> "" Then
						Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
			}	
		</script>
</div>
    <form id="form1" runat="server">
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>

        <%
            'blnAdd = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "001")
            'blnEdit = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "011")
			%>
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
					    <td colspan='4'>&nbsp;QR Planning</td>
				    </tr>
				    <tr style="height:24">
				        <td noWrap align='left'>
				            &nbsp;Period
				            <%
				                Response.Write("<input id='txtPeriodDate' name='txtPeriodDate' type='text' class='InputText' maxLength='10' value='" & CommonFxn.DateCheck.DateToString(Now(), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' style='width:90px' TabIndex='0' runat='server'/>")
				                Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtPeriodDate','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
							%>
				        </td>
					    <td noWrap align='left'>
						    &nbsp;Search
						    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
						    <input id="ButtMore" class="InputButtonBorder XXSmall" style="width: 70px;height: 20px" type="button" value="Adv Search" name="ButtMore" onclick="javascript:Criteria()" />
					    </td>
					    <td noWrap align='left'>&nbsp;
						    <%if cboPage.Items.Count > 1 then %>
							    Page No.&nbsp;
							    <asp:dropdownlist id="cboPage" runat="server" Height="22" Width="139px" Font-Size="XX-Small"></asp:dropdownlist>
							    <input id="btnPageGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnPageGo" runat="server" />
							    <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="<" name="btnPageBack" runat="server" />
							    <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value=">" name="btnPageNext" runat="server" />
							    &nbsp;&nbsp;
						    <%end if%>
					    </td>
					    <td noWrap align='right'>
						    <%
						        ' If blnAdd = 0 Then
						        Response.Write("<input id='btnAdd' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='Add(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnAdd'>&nbsp;")
						      '  End If
						    %>	
					    </td>
				    </tr>
				  </table>        
       <%FillGrid()%>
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
