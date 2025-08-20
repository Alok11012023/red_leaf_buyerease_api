<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.QualityDefTypeBatchWise" CodeFile="QualityDefTypeBatchWise.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">

<head id="hdrQualityDefTypeBatchWise" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
  
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

			<table cellspacing="0" cellpadding="2" width="100%" border="0">
			    <tr class="GroupHead" style="height:22px">
				    <td style="width:90%"  nowrap align="left" colspan='7'><a id="Top">&nbsp;Quality Defects</a>&nbsp;</td>
				    <td style="width:10%" noWrap align="right">
					    <input id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:CloseME()" type="button" value="Exit" tabindex='76' />&nbsp;
				    </td>
			    </tr>
			
                <tr>    
                    <td  align="left" colspan="6" class="BorderBottom">
                        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
                    </td>
                    <td width='1%' align="right" colspan="2" class="BorderBottom">
			            <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type="submit" value="Update" runat="server" tabindex ='91' style="Width: 60px; HEIGHT: 20px" />
                    </td>
                </tr>

                <tr>
                    <!-------Defect Code------------------>
                    <td style="width:1%" nowrap class="BorderLeft BorderRight questext2">&nbsp;Code<sup>*</sup>&nbsp;</td>
			        <td style="width:1%" class="BorderRight"> 
			           <%
			            Response.Write("<input type='text' id='txtDefectCode' name='txtDefectCode' maxLength='20' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("Code"), "'", "&#39;") & "' class='InputNoBorder ErrorMessage Bold' style='width:100px' TabIndex='1' />")
			           %>
			        </td>
			        <!-------Defect Name------------------>
			        <td style="width:1%" nowrap class="BorderRight questext2">&nbsp;Name<sup>*</sup>&nbsp;</td>
			        <td style="width:45%" colspan='2' class="BorderRight"> 
			           <%
			               Response.Write("<input type='text' id='txtDefectName' name='txtDefectName' maxLength='250' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("DefectName"), "'", "&#39;") & "' class='InputNoBorder questext2 Bold' style='width:100%' TabIndex='2' />")
			           %>
			        </td>
			        
			         <!-------Defect Type ------------------>
			        <td style="width:1%"  nowrap class="BorderRight questext2">&nbsp;Type&nbsp;</td>
			        <td nowrap style="width:1%" class="BorderRight questext2">
			        
			           <%
			            'Critical
                        Response.Write("<input type='checkbox' name='chkCritical' id='chkCritical' value='1' " & Iif(dtHdr.Rows(0).Item("chkCritical")=1, " checked ", "") &  Iif(intMode > 0, "", "disabled") & " />")
                        Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkCritical)'>Critical</a>&nbsp;&nbsp;")
                        'Major
                        Response.Write("<input type='checkbox' name='chkMajor' id='chkMajor' value='1' " & Iif(dtHdr.Rows(0).Item("chkMajor")=1, " checked ", "") &  Iif(intMode > 0, "", "disabled") & " />")
                        Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkMajor)'>Major</a>&nbsp;&nbsp;")
                        'Minor
                        Response.Write("<input type='checkbox' name='chkMinor' id='chkMinor' value='1' " & Iif(dtHdr.Rows(0).Item("chkMinor")=1, " checked ", "") &  Iif(intMode > 0, "", "disabled") & " />")
                        Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkMinor)'>Minor</a>")
			           %>
			        </td>
			      
			        <td rowspan='2' style="WIDTH:110px"  nowrap valign='bottom' align='right'>
                        <%If mnuAdd.DisplayVisible Then%>
                        <cc1:C1Menu ID="mnuAdd" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                            ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
                           
                        <%End If %>
                    </td>
                </tr>
                <tr>
                    <!-------Defect Group------------------>
                    <td style="width:1%" nowrap class="BorderLeft BorderRight BorderTop questext2">
                        &nbsp;<a href="javascript: jsCallMasterForm('500')" class="questions">Group</a>&nbsp;</td>
			        <td style="width:1%" class="BorderRight"> 
					    <asp:dropdownlist id="cboDCLType" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="17" valign="Top"></asp:dropdownlist>
				        <%
				            If Not cboDCLType.Visible And cboDCLType.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboDCLType.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboDCLType.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
			        </td>
			        <!-------Inspection Stages ----------->
			        <td style="width:1%" nowrap class="BorderRight BorderTop questext2">&nbsp;Stages&nbsp;</td>
			        <td style="width:47%" colspan='4' class="BorderRight BorderTop questext2"> 
			           <%
			                Response.Write(InspectionStageCheckboxList)
			           %>
			        </td>
			        
                </tr>
            </table>

            <%
                DisplayProductList()


                Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr height='22px'>")
                Response.Write("<td colspan='3' align='left' valign='middle' class='BorderPageBottom silver XXSmall Italic'>")
                Response.Write("&nbsp;" & Trim(strAuditLog) & "&nbsp;</td>")
                Response.Write("<td nowrap align='right' valign='middle' class='BorderPageBottom silver XXSmall Italic'>")
                Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                    & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                    & " href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
                Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
            %>
	            
            <input type='button' name='btnQualityDefectTypeBatchWise_AddRow' id='btnQualityDefectTypeBatchWise_AddRow' onclick='QualityDefectTypeBatchWise_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />
            <input type='hidden' name='hdQualityDefectTypeBatchWise_AddRowDs' id='hdQualityDefectTypeBatchWise_AddRowDs' />
            <input type='hidden' name='hdQualityDefectTypeBatchWise_AddRowID' id='hdQualityDefectTypeBatchWise_AddRowID' />
            <input type='hidden' name='hdQualityDefectTypeBatchWise_Save' id='hdQualityDefectTypeBatchWise_Save' />

			<input type="hidden" name="hdQDRowID" id="hdQDRowID" value="<%=strpRowID%>" /> 
			<input type="hidden" name="hdInspectionStage" id="hdInspectionStage" value="<%=Trim(dtHdr.Rows(0).Item("InspectionStage"))%>" /> 
			<input type="hidden" name="hdSaveDetail" id="hdSaveDetail" /> 
             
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
