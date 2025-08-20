<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MaterialEntry" CodeFile="MaterialEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMatEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <!-- Changes made by Mohit ---------->
     <script type="text/javascript" language="javascript">         
         function OpenRawMatHelp(optionID, txtText, txtID, sItemTypeID, sItemCatgID, strPRowID) {
             var sURL, sParam, sSearchOn;
             sSearchOn = strPRowID != '' ? "Mat.pRowID<>\'" + strPRowID + "\'" : '';
             sParam = "OptionID=" + optionID + "&IdField=" + txtID + "&TextField=" + txtText + "&ItemTypeID=" + sItemTypeID + "&ItemCatgID=" + sItemCatgID + "&SearchOn=" + sSearchOn + "&intmode=2&NAVMode=6";
             OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
         }
         function RawMaterial_OnHelpSelected() {
            var sID, aVal;
            sID = GetValueByID('hdRawMatID');
            aVal = sID.split('|');            
            SetValueByID('hdRawMatID', '', allTrim(aVal[0]));           
        }
     </script>
     <!--------------------------------->
     
		<form id="Form1" method="post" runat="server" onsubmit="return callsubmit()">
	<%	    If Not dtCategory Is Nothing Then
	        If dtCategory.Rows.Count > 0 Then%>
			<table cellspacing="0" cellpadding="1" border="0" width="100%">
			<!------------- Top Band----------------------------->
				<tr class="GroupHead"> 
					<td width="90%" nowrap align ="left"  colspan="9">
						<a name="Top">&nbsp;<%=DtCategory.rows(0).item("Category")%> Detail(s)</a>
					</td>
					<td width="10%" nowrap align="right">
						<input id="BtnClose"  class="InputTopButton" onclick="javascript:CloseME()" type="button" value="Exit" name="BtnClose">
					</td>
				</tr>
				<tr>
					<td align="left" colspan="7" width="70%" valign="top" class="BorderLeft BorderBottom questext2">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="true" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td noWrap colspan="3" width="30%" align="right" valign="top" class="BorderRight BorderBottom questext2">&nbsp;
						<%'if intmode > 0 then%>
						<input type="submit" class="InputButtonBorder XXSmall" id="btnUpdate" value='Update' runat="server" name="btnUpdate" TabIndex='48' />
							<%'If intMode <> 1 And CommonFxn.GetOption(trim(Mid(strOptionID, 1, 6)) & "001", strItemType) Then%>
								<input type="submit" id="btnCopy" class="InputButtonBorder XXSmall" value='Save As' runat='server' name="BtnCopy" />
							<%'End If%>
						<%'end if%>
					</td>
				</tr>
				<tr>
					<td nowrap width="10%" align="left" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Code</td>
					<td nowrap width="60px" align="left" class="BorderRight BorderBottom questext2">
                        <%
                            If CommonFxn.CodeGenerationLogic.IsFeedable("93") Then                            
                                Response.Write("<input class='InputNoBorder' type='text' id='MatCode' name='MatCode' " & IIf((intMode > 0) And CommonFxn.CodeGenerationLogic.IsFeedable("93"), "", "readonly") & " value='" & FrontObject.removeZeros(dtMaterial.Rows(0).Item("ItemNo"), 2) & "' />")
                            Else
                                Response.Write("<input class='InputNoBorder' readonly type='text' id='MatCode' name='MatCode' value='" & FrontObject.removeZeros(dtMaterial.Rows(0).Item("ItemNo"), 2) & "' />")
                            End If
                        %>
                    </td>
                     <td noWrap width='10%' class="BorderRight BorderBottom questext2">
    				    <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "TA" & Chr(34) & ")'>Work Flow</a>", "Work Flow")%>&nbsp;</td>
				    <td nowrap width='10%' align="left" class="BorderRight BorderBottom questext2">
		                <asp:dropdownlist id='cboWorkFlow' runat='server' Height='22px' Width='180px' Font-Size='x-small'></asp:dropdownlist>
				    </td>
                     <td width='10%' class="BorderRight BorderBottom questext2">
    				    <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "050" & Chr(34) & ")'>Unit</a>", "Unit")%>&nbsp;</td>
				    <td nowrap width='10%' align="left" class="BorderRight BorderBottom questext2">		                
                        <%  
                        Dim strOnChange As String
                             strOnChange = "SetComboBoxByID(" & Chr(34) & "cboUnit" & Chr(34) & ", " & Chr(34) & "hdUnitID" & Chr(34) & ", " & Chr(34) & Chr(34) & ")"
                             Response.Write(" <select id='cboUnit" & "' name='cboUnit" & "' " & _
                         " " & IIf(intMode > 0, " onchange='" & strOnChange & "'  ", " disabled ") & " class='InputBorder questext2' style='width:100px;font-size:x-small;height:22px;'></select>")
                        Response.Write(" <input type='hidden' id='hdUnitID" & "' name='hdUnitID" & "' value='" & dtMaterial.Rows(0).Item("PurchUnitID") & "' />")
                        %>
				    </td>
                    <td width='10%' class="BorderRight BorderBottom questext2">&nbsp;Calculation&nbsp;Formula&nbsp;</td>
				    <td nowrap width='10%' align="left" class="BorderRight BorderBottom questext2">
		                <asp:dropdownlist id='cboCalFormula' runat='server' Height='22px' Width='140px' Font-Size='x-small'></asp:dropdownlist>
				    </td>
				    <%If intMode > 0 And Trim(strpRowID) <> "" And IsRMStock > 0 And (IsColor + IsWidth) = 0 Then%>
			        <td nowrap width='10%' align='left' valign='middle' class="BorderRight BorderBottom questext2">&nbsp;Stock Level<sup>&nbsp;MIN</sup>&nbsp;</td>
			        <td width='10%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>
					    <%
					        Response.Write("<input type='text' id='txtItemMinStock' name='txtItemMinStock' maxLength='10' style='text-align:right' " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " value='" & Format(DtMaterial.Rows(0).Item("MinStock"), "##0.##") & "'  class='inputNoBorder' style='width:90px' />")
					        Response.Write("<input type='hidden' id='txtItemStockRowID' name='txtItemStockRowID' value='" & Trim(DtMaterial.Rows(0).Item("MinStockRowID")) & "' />")
					    %>
					</td>
					<%Else %>
					    <td colspan='2' width='20%' align='center' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;</td>
					<%End If %>
				</tr>
                <!------------- Raw Material, Procurement Unit , Changes made by Mohit --------------> 
                <tr>
                    <td nowrap width='10%' align='left' valign='middle' class="BorderRight BorderBottom questext2">&nbsp;Raw Material</td> 
                    <%
                        Response.Write("<td nowrap align='left' class=' BorderRight BorderBottom questext2'>")
                        Response.Write("<input type='text' id='txtRawMat' name='txtRawMat' class='InputNoBorder' readonly value='" & Trim(dtMaterial.Rows(0).Item("RawMaterialDescr")) & "' onfocus='RawMaterial_OnHelpSelected()'" & "' />")
                        Response.Write("<input type='hidden' name='hdRawMatID' id='hdRawMatID' value='" & Trim(dtMaterial.Rows(0).Item("RMaterialID")) & "' />")
                        Response.Write("<img style='CURSOR: pointer' onclick=javaScript:OpenRawMatHelp('" & strOptionID & "','txtRawMat','hdRawMatID','" & strItemType & "','" & strCatgID & "','" & strpRowID & "') alt='Select Raw Material' "& CommonFxn.CodeGenerationLogic.GetFieldToolTip(0,"Select Raw Material") &" src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' />")
                        Response.Write("</td>")
                    %>
                    <td nowrap width="10%" align="left" class="BorderRight BorderBottom questext2">
                   
                     <%="&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "050" & Chr(34) & ")'>Purchase Unit</a>", "Purchase Unit")%>&nbsp;
                    </td>
                    
                     <td nowrap width='10%' colspan='7' align="left" class="BorderRight BorderBottom questext2">
                      <%                          
                        strOnChange = "SetComboBoxByID(" & Chr(34) & "cboPurchaseUnit" & Chr(34) & ", " & Chr(34) & "hdPurchaseUnitID" & Chr(34) & ", " & Chr(34) & Chr(34) & ")"
                        Response.Write(" <select id='cboPurchaseUnit" & "' name='cboPurchaseUnit" & "' " & _
                         " " & IIf(intMode > 0, " onchange='" & strOnChange & "' ", " disabled ") & " class='InputBorder questext2' style='width:180px;font-size:x-small;height:22px;'></select>")
                          Response.Write(" <input type='hidden' id='hdPurchaseUnitID" & "' name='hdPurchaseUnitID" & "' value='" & dtMaterial.Rows(0).Item("PurchUnitID2") & "' />")
                      %>
		                
				    </td>
                </tr>
				<!--------------------------------------------------->

				<!------------- Components -------------------------->
				<%
				    Dim intloop, CellPut As Integer
				    Dim strLvlDs As String
		    	
				    CellPut = 0
				    For intloop = 1 To 50
				        If Trim(dtCategory.Rows(0).Item("Level" & intloop)) <> "" Then
				            If dtMaterial.Rows.Count > 0 Then
				                strLvlDs = dtMaterial.Rows(0).Item("Level" & intloop)
				            Else
				                strLvlDs = ""
				            End If
				            If CellPut Mod 2 = 0 Then Response.Write("<tr>")
				            Response.Write("<td width='10%' nowrap align=left class='" & IIf(CellPut Mod 2 = 0, "BorderLeft", "") & " BorderRight BorderBottom questext2'>&nbsp;" & dtCategory.Rows(0).Item("Level" & intloop) & "&nbsp;</td>")
				            Response.Write("<td width='40%' nowrap align=left colspan='4' class='BorderRight BorderBottom questext2'>")
				            Response.Write("<input type=text class='InputNoBorder' style='width:100%'  id='" & "txtLevel" & intloop & "' name='" & "txtLevel" & intloop & "' maxlength='100' value='" & Replace(strLvlDs, "'", "&#39;") & "' " & iif(intmode=0," readOnly ", "") & ">")
    				            Response.Write("</td>")
				            CellPut = CellPut + 1
				            If CellPut Mod 2 = 0 Then Response.Write("</tr>")
				        End If
				    Next
				    If CellPut Mod 2 <> 0 Then Response.Write("<td class='BorderRight BorderBottom questext2' width='50%' colspan='5'>&nbsp;</td></tr>")
				    If blnShowVendor Then
				        Response.Write("<tr id='exItemDescription' name='exItemDescription'>")
				        Response.Write("<td nowrap width='10%' align='left' class='BorderRight BorderBottom questext2' valign='middle'>")
				        Response.Write("&nbsp;<a class='questions' href='javascript:CallVendor(" & Chr(34) & "ASSONAV" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")'>")
				        Response.Write("Vendor</a>&nbsp;")
				        Response.Write("<input type='hidden' id='hdVendorID' name='hdVendorID' value='" & dtMaterial.Rows(0).Item("VendorID") & "' />")
				        Response.Write("</td>")


				        Response.Write("<td noWrap width='20%' colspan='2' align='left' valign='middle' class='BorderBottom questext2'>")
				        Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='" & Replace(dtMaterial.Rows(0).Item("Vendor"), "'", "&#39;") & "' " _
				            & " onclick='javascript:CallVendor(" & Chr(34) & "ASSOENTRY" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")' " _
				            & " readonly class='InputNoBorder' style='width:96%' TabIndex='68' />")
				        Response.Write("</td>")
				        Response.Write("<td noWrap width='10%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
				        If intMode > 0 Then
				            Response.Write("<img style='CURSOR: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "960" & Chr(34) & ", " & Chr(34) & "hdVendor" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ")' alt='Select Vendor' "& CommonFxn.CodeGenerationLogic.GetFieldToolTip(0,"Select Vendor") &" src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='78' />")
				        Else : Response.Write("&nbsp;")
				        End If
				        Response.Write("</td>") 
				        Response.Write("<td width='60%' colspan='6' class='BorderRight BorderBottom questext2' align='left'>&nbsp;</td>")
				        Response.Write("</tr>")
				    End If

				    %>
				<tr> 
                <td nowrap valign="top" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Remarks&nbsp;</td>
					<td nowrap align="left" class="BorderRight BorderBottom questext2" colspan='9'>
						<textarea id='Remarks' class='InputNoBorder' <%=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Enter Remark") %> name='Remarks' rows='8' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' <%=iif(intmode=0," readOnly ", "")%>><%=DtMaterial.Rows(0).Item("Remarks")%></textarea>
					</td>
				</tr>
				<tr>
				  	<td colspan="10" class='FourPX'>&nbsp;</td>
				</tr>	
				</table>		
			
            <!--================Stock Level And Rate List====================================================-->
                <%  
                   
                    DisplayRawMaterialInfo()
                    ' --- Change By Virendra Singh 21-03-2015 for Add Multiple Raw Material Against one Material--------
                    DisplayRawMaterialList()
                    '---------Changes made by Mohit------------------------
                    DisplayProcessList()
                    
                    ' === Footer ========================================================================================
                    Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                    Response.Write("<tr>")
                    Response.Write("<td colspan='5' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
                    Response.Write("<td nowrap align='Right' class='BorderPageBottom silver XXSmall' height='20'>&nbsp;")
                    Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                         & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                         & " href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a>")
                    Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                    Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")

                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                    Response.Write("<tr>")
                    Response.Write("<td colspan='6'>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    Response.Write("</table>")
                    ' ===================================================================================================
                %>
             <!--============================================================================================-->
                <%--<table cellspacing="0" cellpadding="1" width="100%" border="0">
                     <tr>
	                    <td  class='BorderBigSepBottom'>&nbsp;</td>
	                </tr>    
                    <tr><td class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td></tr>
                </table>--%>
    			<input type="hidden" id="hdpRowID" name="hdpRowID"  value="<%=strpRowID%>" /> 
    			<input type="hidden" id="hdStockLevel" name="hdStockLevel" /> 
    			<input type="hidden" id="hdRateList" name="hdRateList" /> 
                <input type='hidden' name='hdStockLevel_AddRowDs' id='hdStockLevel_AddRowDs' />
                <input type='hidden' name='hdStockLevel_AddRowID' id='hdStockLevel_AddRowID' />
                <input type='hidden' name='hdStockLevel_Save' id='hdStockLevel_Save' />
                
			<!--------------------------------------------------->
        <%End If%>
    	<% End If %>
          <!-- Add Calender -->
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"  UseEmbeddedVisualStyles="true"  CultureInfo="en-US"  ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>
            <!------------------>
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
    <%
        Response.Write("<input type='button' name='btnMaterialProcess_AddRow' id='btnMaterialProcess_AddRow' onclick='MaterialProcess_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
        Response.Write("<input type='hidden' name='hdMaterialProcess_AddRowDs' id='hdMaterialProcess_AddRowDs' />")
        Response.Write("<input type='hidden' name='hdMaterialProcess_AddRowID' id='hdMaterialProcess_AddRowID' />")
        Response.Write("<input type='hidden' name='hdMaterialProcess_Save' id='hdMaterialProcess_Save' />")
        Response.Write("<input type='hidden' id='hdRawMaterialID' name='hdRawMaterialID' /> ")
        Response.Write("<input type='hidden' name='hdRawMaterial_Save' id='hdRawMaterial_Save' />")
        Response.Write("<input type='text' id='txtRawMaterial' name='txtRawMaterial' style='height:0px; width:0px;' value='' onfocus='javascript:AddSelectedRawMaterial()' /> ")
        %>
		</form>
	</body>
</html>
