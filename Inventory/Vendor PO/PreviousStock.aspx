<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.PreviousStock" CodeFile="PreviousStock.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="hdrMadeupHelpList" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
     
		<script type="text/javascript" language="javascript">

		function selectme(pRowID,param,Qty) 
			{

            <%
         
            response.write("window.opener.document.Form1." & HelpTextfield & ".value=pRowID;" & vbnewline)

			response.write("window.opener.document.Form1." & HelpIdfield  & ".value=param;" & vbnewline)
            response.write("window.opener.document.Form1." & HelpREMQTY  & ".value=Qty;" & vbnewline)
            
            %>
			   
				window.close();
			}


        
       

		function pload(){
                InitJS('MadeupHelpList', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
			}
		
		</script>
   
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID = "smMadeupHelpList" runat="server"></asp:ScriptManager>
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
            <% If strHelpType = "STK" Then%>
				<tr class="GroupHead" style="height:22">
					<td align="left"  width="40%" colspan="1">&nbsp;<%= strMRPRefDesc%>&nbsp;
					</td>
                    <td align="left"  width="30%" colspan="1">
					</td>
					<td align="right"  width="30%" colspan="1">
				    <input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnHome" />
					</td>
				</tr>
              <% End If%>
				<tr  style="height:28px">
					<td noWrap valign="middle" >

                   
                           &nbsp;Process&nbsp;
						<asp:dropdownlist id="cboPActivity" runat="server" Height="22" Width="150px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;

					</td>

					<td nowrap valign="middle" align="center">Search:&nbsp;
						<input id="txtSearch" class='InputBorder' style="WIDTH: 100px" type="text" name="txtSearch" runat="server" /> 
							<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" class="InputButtonBorder XXSmall" runat="server"/>
					</td>
					<td nowrap align="right" valign="middle">
                     <%
                            Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                            Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                            If intTotalPages > 1 And intSelectedPage > 0 Then
                                Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                            End If
                            If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                                Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                            End If

                            Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						%>  
                        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
					    &nbsp;
					</td>
				</tr>
			</table>


            <%
                FillGrid()
                %>

			

        
			<input type="hidden" name='hdItemRowID' id='hdItemRowID'/>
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

            <cw1:C1Window ID="C1Window2" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
                <ContentTemplate>
                <table Id='SelectData_Tbl' name='SelectData_Tbl' Width='100%' cellspacing='0' cellpadding='1'  border='0'>
                </table>
                </ContentTemplate>
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->
		</form>
	</body>
</html>
