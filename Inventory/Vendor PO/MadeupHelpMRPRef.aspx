<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MadeupHelpMRPRef" CodeFile="MadeupHelpMRPRef.aspx.vb" %>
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

		function selectme(pRowID,param) 
			{ 
            
				<%
					response.write("if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & " != null)" & vbnewline)
					response.write("{" & vbnewline)

					response.write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=param;" & vbnewline)

					response.write("window.opener.document.Form1." & HelpIdfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=pRowID;" & vbnewline)
									
                   
                    If Trim(HelpButtonOnSelction) <> "" Then
                    response.write("    var obj = GetParentObjectByID('" & Trim(HelpButtonOnSelction) & "');" & vbNewLine)
                    response.write("    if(obj != null) obj.click();" & vbNewLine)
                    response.write("    " & vbNewLine)

                    response.write("}" & vbnewline)
                End If

				%>
                

				window.close();
			}


            function SelectMe(ReturnStr,ReturnID) 
			{ 
            
				<%
					response.write("if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & " != null)" & vbnewline)
					response.write("{" & vbnewline)

					response.write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=ReturnStr;" & vbnewline)

					response.write("window.opener.document.Form1." & HelpIdfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=ReturnID;" & vbnewline)
									
                   
                    If Trim(HelpButtonOnSelction) <> "" Then
                    response.write("    var obj = GetParentObjectByID('" & Trim(HelpButtonOnSelction) & "');" & vbNewLine)
                    response.write("    if(obj != null) obj.click();" & vbNewLine)
                    response.write("    " & vbNewLine)

                    response.write("}" & vbnewline)
                End If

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
            <%  'Apply Header Footer 23June2015(By DK)
               
                If strHelpType = "MRP_VPO01_1" Then
                    sValueTest="<input id='BtnMultipleSelect' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 22px;' onclick=javascript:MultipleOnSelect_VPOMRP_01_1() type='button' value='Select' name='BtnMultipleSelect' />&nbsp;<input id='btnHome' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 22px;' onclick=javascript:CloseME() type='button' value='Exit' name='btnHome' />"
                Else
                    sValueTest = IIf(strHelpType = "MRP_VPO01", " <input id='BtnViewMat' class='InputTopButton' style='WIDTH: 100px; HEIGHT: 22px' onclick=javascript:ViewMat_List() type='button' value='View Material List' name='BtnViewMat' />&nbsp;<input id='BtnMultipleSelect' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 22px;' onclick=javascript:OnMultipleSelect_VPOMRP_01() type='button' value='Select' name='BtnMultipleSelect' />", IIf(strHelpType = "MRP_VPO11", "<input id='BtnMultipleSelect' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 22px;' onclick=javascript:OnMultipleSelect_VPOMRP_11() type='button' value='Select' name='BtnMultipleSelect' /><input type='hidden' value='' id='hdVPO_11' name='hdVPO_11' />", "")) & "&nbsp;<input id='btnHome' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 22px;' onclick=javascript:CloseME() type='button' value='Exit' name='btnHome' />"
                End If
                
                FrontObject.GetPageHeader("MadeupHelpMRPRef", IIf(ShowHeaderHelpType > 0, True, False), False, 2, 1, "&nbsp;" & strMRPRefDesc & "&nbsp;", sValueTest)
               
             %>
			
				
				<tr  style="height:28px">
					<td noWrap valign="middle" >

                    <% If strHelpType = "MRP_VPO31" Or strHelpType = "MRP_VPO36" Then%>
                           &nbsp;Production Activity&nbsp;
						<asp:dropdownlist id="cboPActivity" runat="server" Height="22" Width="200px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;

                    <% Else%>
                       

<div id="Mat_List" name="Mat_List" style="display:none;">

<asp:Panel id="Panel3"  runat="server">
<table name='MRPRef_Addin_VPO01' id='MRPRef_Addin_VPO01'  cellspacing='0' cellpadding='1' width='100%' border='0'>
<tr class='silver' height='22'>
<td colspan='1' class='BorderLeftSilver BorderTopSilver BorderRightSilver BorderBottomSilver'>
&nbsp;<img style='cursor: pointer' onclick='ShowTree("MRPRef_01")' alt=''  src="../../sysImages/Minus.gif" name='exImgMRPRef_01' id='exImgMRPRef_01' />
&nbsp;<a id='aMatList' name='aMatList' class='questext Bold SmallCaps' href='javascript:ShowTree("MRPRef_01")'>Material List</a>&nbsp;&nbsp;&nbsp;
</td>
<td colspan='1' class='BorderLeftSilver BorderTopSilver BorderBottomSilver'>
&nbsp;&nbsp;&nbsp;<img style='cursor: pointer'  alt='Drag Material List'  src="../../sysImages/drag_arrow.png" title='Drag Material List' name='Img1Drag' id='Img1Drag' />
</td>
<td colspan='1' class='BorderTopSilver BorderRightSilver BorderBottomSilver'>
&nbsp;&nbsp;&nbsp;<img style='cursor: pointer' onclick='CloseMat_List()' alt=''  src="../../sysImages/delete.ico" title='Close' name='Img1Close' id='Img1Close' />
</td>
</tr>

<tr id='exMRPRef_01' name='exMRPRef_01'>
<td colspan='3' class='BorderLeftSilver BorderRightSilver BorderBottomSilver'>
          
<%--<table Id='SelectData_Tbl' name='SelectData_Tbl' Width='100%' cellspacing='0' cellpadding='1'  border='0'>
      
</table>--%>
			
</td>
</tr>


</table>
</asp:Panel>

<ajaxToolkit:DragPanelExtender ID="DPE1" runat="server"
    TargetControlID="Panel3"
    DragHandleID="Panel3" />

</div>



                    <%End If%>
                 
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
			    If strHelpType = "MRP_VPO01" Then
			        FillGrid_01()
			    ElseIf strHelpType = "MRP_VPO11" Then
			        FillGrid_11()
			    ElseIf strHelpType = "MRP_VPO01_1" Then
			        FillGrid_01_1()
			    Else
			        FillGrid_31_36()
			    End If
				
			%>

            
            <br />
            <br /><br /><br /><br /><br /><br />
            <% 'Apply Header Footer 23June2015(By DK)
                FrontObject.GetPageFooter("MadeupHelpMRPRef", False, True, 1, 1, "<div class='XXSmall Italic'></div>", "<div class='XXSmall Italic'><font></font></div>")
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
