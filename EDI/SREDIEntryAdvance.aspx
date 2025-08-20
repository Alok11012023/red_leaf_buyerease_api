<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SREDIEntryAdvance" CodeFile="SREDIEntryAdvance.aspx.vb"  validateRequest="false" EnableEventValidation="false" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSREDIEntryAdvance" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
<div runat="server">
    <script type="text/javascript" language="javascript">
		//========================= Save Validations ======================================
        function callSubmit(jMode) {
            if(!jsOnSave_EDIImages()) return false;
            return true;
        }

        function SaveAssoHdrDetails(sAssoTypeID, sAssoName) {
            var sObj, jReturnValue='', sAssoID='', arr;
            if(IsBlank(sAssoTypeID)) return;
            sObj = ((sAssoTypeID=="01") ? "Customer" : "Vendor");
            if(IsBlank(sAssoName)){
                alert('Cannot insert master with blank Name');
                return;
            }
            jReturnValue = SREDIEntryAdvance.SaveAssoDtl(sAssoName, sAssoTypeID).value;

            if(jReturnValue == null || IsBlank(jReturnValue)) return;
            arr = jReturnValue.split('|');

            if(arr.length > 1 && !IsBlank(arr[1])){
                SetValueByID('txt' + sObj, '', sAssoName);
                SetValueByID('hd' + sObj + 'ID', '', arr[1]);
                SetAttributeByID('imgNew' + sObj + 'ID', 'img', 'display', 'none'); 
                return;
            }
            else if(!IsBlank(arr[0])) {alert(arr[0]); return;}
            if (sAssoTypeID=="01"){
                CustomerSelected();
            }
        }

        function CustomerSelected(){   
            var objMR, sCustomerID, jReturnValue;
            SetNewImage('CustomerID');
            if(<%=CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~07~01")%> > 0) return;

            sCustomerID = GetValueByID('hdCustomerID');
            objMR = GetObjectByID('<%=cboMR.ClientID%>');

            if(IsBlank(sCustomerID) || objMR == null || objMR == undefined) return;
            jReturnValue = SREDIEntryAdvance.GetComboValue(''+GetValueByID('CustomerID')+'', '', '');
            if(jReturnValue == null || IsBlank(jReturnValue.value)) return;
            FillComboString(objMR, jReturnValue.value, GetValueByID('hdMRID'));
            objMR.disabled = objMR.length < 1;
            objMR.enable = objMR.length > 1;
        }

        function SaveCategoryDetails(sCategoryName)
            {
                var jReturnValue='', sAssoID='', arr;
                if(IsBlank(sCategoryName)){
                    alert('Cannot insert master with Blank Name');
                    return;
                }

                jReturnValue = SREDIEntryAdvance.SaveCategory(sCategoryName).value;

                if(jReturnValue == null || IsBlank(jReturnValue)) return;                
                arr = jReturnValue.split('|');

                if(arr.length > 2 && !IsBlank(arr[1])){
                    SetValueByID('txtCategory', '', sCategoryName);
                    SetValueByID('hdCategoryID', '', arr[1]);
                    SetValueByID('hdCategoryID2', '', arr[1]);
                    SetValueByID('hdSubCategoryID', '', arr[2]);
                    SetAttributeByID('imgNewCategoryID', 'img', 'display', 'none'); 
                    return;
                }
                else if(!IsBlank(arr[0])) {alert(arr[0]);}
            }

        function SaveProductDetails(sProdName){
            var jReturnValue='', sAssoID='', arr, sSubCatgID='';

            sSubCatgID = GetValueByID('hdSubCategoryID');
            if(IsBlank(sSubCatgID)){
                alert('Cannot insert master without category');
                return;
            }
                
            if(IsBlank(sProdName)){
                alert('Cannot insert master with blank Name');
                return;
            }

            jReturnValue = SREDIEntryAdvance.SaveProduct(sProdName, sSubCatgID).value;

            if(jReturnValue == null || IsBlank(jReturnValue)) return;
            arr = jReturnValue.split('|')                
            if(arr.length > 1 && !IsBlank(arr[1])){
                SetValueByID('txtProduct', '', sProdName);
                SetValueByID('hdProductID', '', arr[1]);
                SetValueByID('hdProductID2', '', arr[1]);
                SetAttributeByID('imgNewProductID', '', 'display', 'none');  
                return;                
            }
            else if(!IsBlank(arr[0])) {alert(arr[0]);}
        }

        function SaveItem(sIntroCode) {
            var strProdID, strParam, strReturnField;
            if(IsBlank(GetValueByID('hdProductID',''))){
                alert('ProductID is Blank');
                return;
            }

            strProdID = GetValueByID('hdProductID','');
            strParam = sIntroCode + '!~|' + strTrans(GetValueByID('txtDescription'),'&','$!') + '!~|' + GetValueByID('hdCustomerID') + '!~|' + GetValueByID('hdVendorID');
            strReturnField = ""; // strReturnField = 'hdSRItemID!~|txtClientItemCode';

            if(IsBlank(strProdID) || IsBlank(strParam)) return;
		    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=&Mode=1&ProdID="+strProdID+"&Param="+strParam+"&ReturnField="+strReturnField+"","_blank","toolbar=no, status=yes, scrollbars");
        }
        //=================================================================================

		//========================= Form Level Functions ==================================   
        function CategorySelected() {
            var jReturnValue='';
            SetNewImage('CategoryID');
            if(IsBlank(GetValueByID('hdCategoryID','')) || (GetValueByID('hdCategoryID2') == GetValueByID('hdCategoryID'))) return;
            SetValueByID('hdCategoryID2', '', GetValueByID('hdCategoryID'));
            
            jReturnValue = SREDIEntryAdvance.GetSubCategory(GetValueByID('hdCategoryID',''), GetValueByID('txtCategory',''));
            if(jReturnValue != null && !IsBlank(jReturnValue.value)){              
                SetValueByID('hdSubCategoryID', '', jReturnValue.value);
            }
            if(!IsBlank(GetValueByID('hdProductID'))) {
                SetValueByID('txtProduct', '', ''); 
                SetValueByID('hdProductID', '', '');
                SetValueByID('hdProductID2', '', '');
            }
            SetAttributeByID('imgNewProductID', 'html', 'display', '');

             if(!IsBlank(GetValueByID('hdSRItemID'))) {
                SetValueByID('txtClientItemCode', '', '');
                SetValueByID('hdSRItemID', '', '');
                SetAttributeByID('imgNewSRItemID', 'html', 'display', '');
            }

        }

        function ProductSelected(){
            SetNewImage('ProductID');
            if(IsBlank(GetValueByID('hdProductID')) || (GetValueByID('hdProductID2') == GetValueByID('hdProductID'))) return;
            SetValueByID('hdProductID2', '', GetValueByID('hdProductID'));

            if(!IsBlank(GetValueByID('hdSRItemID'))) {
                SetValueByID('txtClientItemCode', '', '');
                SetValueByID('hdSRItemID', '', '');
            }
            SetAttributeByID('imgNewSRItemID', 'html', 'display', '');
        }

        function SetNewImage(sObj){
            SetAttributeByID('imgNew' + sObj, 'html', 'display', (IsBlank(GetValueByID('hd' + sObj)) ? '' : 'none'));
        }

//     function SampleRequestSelected(){
//        if(IsBlank(GetValueByID('txtSampleRequestID2', ''))) return;
//                
//        SetValueByID('txtSampleRequestID2', '', '');
//        SetAttributeByID('<%=btnUpdate.ClientID%>', '', 'click', '');
//    }
        //=================================================================================

	    //========================= Open Masters / Help ===================================
        function OpenItemEntry(jIdx)
		    {
			    if(IsBlank(GetValueByID('hdSRItemID'))) return;			   
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + GetValueByID('hdSRItemID') + "&Mode=2&ProdID=&Param=","_blank","toolbar=no, status=yes, scrollbars");
            }  

    	    function jsOpenProductHelp() {
                var sSearchOn = "chrVal3='" + GetValueByID('hdSubCategoryID') + "'";
                jsOpenHelp("25", "txtProduct", "hdProductID", "btnProduct", sSearchOn, -1);
            }

            function jsOpenItem() {
                var sSearchOn = "ProdID='" + GetValueByID('hdProductID') + "'";
                jsOpenHelp("733", "txtClientItemCode", "hdSRItemID", "btnClientItemCode", sSearchOn, -1);
            }
	    //=================================================================================

		//========================= Form Load Functions ===================================
	    function pload(){
			if(<%=intRefresh%> == 1) {
                SetParentAttributeByID('btnSearchGo', '', 'click', '');
			}
			if(<%=intCloseMe%>==1)	CloseME();
		}
        //=================================================================================
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' style="height:26">
					<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;EDI Customer Purchase Order</a></td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:CloseME()"/>&nbsp;
					</td>
				</tr>
				<tr style="height:26">
                <td align="left" colspan="3" valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red" Width="100%"></asp:label>&nbsp;
					</td>	
					<td align="right" colspan="3" class="BorderRight BorderBottom" nowrap>&nbsp;
						<input type="submit" name="btnUpdate" id="btnUpdate" value="Save Mapping Details" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 160px; HEIGHT: 20px" tabindex='72'/>
						<input type="submit" name="btnProcess" id="btnProcess" value="Insert Sample Request" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 160px; HEIGHT: 20px" tabindex='72'/>
					</td>			
				</tr>

		        <!----------- EDI Type, Profile, & Status --------------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;EDI Type&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questext2"><% Response.Write("" & dtEDIHdr.Rows(0).Item("EDITypeDs") & "")%>&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;Profile&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questext2"><% Response.Write("" & dtEDIHdr.Rows(0).Item("ProfileName") & "") %>&nbsp;</td>
					    <%
					        Dim strValue, strValue1, strTooltip As String
					        strTooltip = ""
					        If Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) Then
					            strValue = "Processed on" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recProcessDt"), 0, True, True)
					        ElseIf Not IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
					            strValue = "Skipped on" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recSkipDt"), 0, True, True)
					        ElseIf Val(dtEDIHdr.Rows(0).Item("IsMapped")) = 1 Then
					            strValue = "Mapped on" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recDt"), 0, True, True)
					        Else
					            strValue = "Pending" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recAddDt"), 0, True, True)
					            If Trim(dtEDIHdr.Rows(0).Item("MappingString")) <> "" And Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then 
					                strTooltip = "title='header=[Not Mapped] body=[" & Replace(Trim(dtEDIHdr.Rows(0).Item("MappingString")), "'", "&#039;") & "]'"
					            End If
					        End If

					        Response.Write("<td nowrap width='2%' " & strTooltip & " class='BorderRight BorderBottom questext2 Bold' valign='middle'>")
					        Response.Write("&nbsp;" & strValue & "")
					        Response.Write("&nbsp;</td>")
					    %>
					<td width="18%" nowrap class="BorderRight BorderBottom questext2"><% Response.Write("" & strValue1 & "")%>&nbsp;</td>
				</tr>
              
		        <!----------- Customer, EDI File, & Imported On --------------------------------------->
				<tr style="height: 22px">					
                    <td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questext2" valign="top">&nbsp;<a class="AncHomePage" href="javascript:jsCallMasterForm('ASS','01')">Customer</a>&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questext2">
					    <%
					        Response.Write("<input type='text' id='txtCustomer' name='txtCustomer' class='InputNoBorder AncHomePage' readonly maxlength='100' value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterCustomerName")), "'", "&#39;") & "' style='cursor: pointer; width:75%' onclick='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtEDIHdr.Rows(0).Item("CustomerID") & Chr(34) & ")'/>")
					        Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & Trim(dtEDIHdr.Rows(0).Item("CustomerID")) & "' />")
					        Response.Write("<input type='button' id='btnCustomer' name='btnCustomer' style='width:0px;height:0px; visibility:hidden' onclick='javascript:CustomerSelected()'; />")
					        
					        If intMode > 0 Then
					            Response.Write("<img style='CURSOR: pointer' onclick='jsOpenHelp(" & Chr(34) & "230" & Chr(34) & ", " & Chr(34) & "txtCustomer" & Chr(34) & ", " & Chr(34) & "hdCustomerID" & Chr(34) & ", " & Chr(34) & "btnCustomer" & Chr(34) & ")' alt='Select a Customer ' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgCust' id ='imgCust' />")
					            If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "" AndAlso Trim(dtEDIHdr.Rows(0).Item("ClientName")) <> "" Then
					                Response.Write("<img style='CURSOR: pointer' onclick='javascript:SaveAssoHdrDetails(" & Chr(34) & "01" & Chr(34) & ", " & Chr(34) & Replace(dtEDIHdr.Rows(0).Item("ClientName"), "'", "&#39;") & Chr(34) & ");' alt='Add a Customer' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/add.gif' name='imgNewCustomerID' id='imgNewCustomerID'/>")
					            End If
					        End If
					        
					        If Trim(dtEDIHdr.Rows(0).Item("ClientName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("ClientName") & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("Customer")) & "&nbsp;</span>")
					        End If
					        
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;EDI File&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questext2">
					    <%
					        If Trim(dtEDIHdr.Rows(0).Item("EDIFileName")) <> "" Then
					            strValue1 = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
					                & Trim(dtEDIHdr.Rows(0).Item("EDIFileID")) & "." & Trim(dtEDIHdr.Rows(0).Item("EDIFileExtn")) & Chr(34) & ")"
					            If Trim(dtEDIHdr.Rows(0).Item("FileIcon")) <> "" Then
					                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
					                    & "images/" & Trim(dtEDIHdr.Rows(0).Item("FileIcon"))
					                Response.Write("<img style='CURSOR: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strValue1 & "' />&nbsp;")
					            End If
					            Response.Write("<a class='questext2' href='javascript:" & strValue1 & "'>" & dtEDIHdr.Rows(0).Item("EDIFileName") & "</a>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;Imported on&nbsp;</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questext2">
					    <%
					        Response.Write("" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ImportDt"), 0, True, True) & "")
					    %>
					&nbsp;</td>
				</tr>

		        <!----------- Vendor, MR & Request Date ------------------------------------------------->
				<tr style="height: 22px">
                     <td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questext2" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:jsCallMasterForm('ASS','02')">Vendor</a>&nbsp;
					</td>
					<td width="38%" class="BorderRight BorderBottom questext2" valign="top">
					    <%
					        Response.Write("<input type='text' id='txtVendor' name='txtVendor' class='InputNoBorder AncHomePage' readonly maxlength='100' value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterVendorName")), "'", "&#39;") & "' style='cursor: pointer; width:75%' onclick='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & ", document.Form1.hdVendorID.value )' />")
					        Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & dtEDIHdr.Rows(0).Item("VendorID") & "' />")
					        Response.Write("<input type='button' id='btnVendor' name='btnVendor' style='width:0px;height:0px; visibility:hidden' onclick=javascript:SetNewImage('VendorID') />")
					        
					        If intMode > 0 Then
					            Response.Write("<img style='CURSOR: pointer' onclick='jsOpenHelp(" & Chr(34) & "232" & Chr(34) & ", " & Chr(34) & "txtVendor" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ", " & Chr(34) & "btnVendor" & Chr(34) & ")' alt='Select a Vendor ' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgVendor' id='imgVendor' />")
					            If Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "" AndAlso Trim(dtEDIHdr.Rows(0).Item("VendorName")) <> "" Then
					                Response.Write("<img style='CURSOR: pointer' onclick='javascript:SaveAssoHdrDetails(" & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & Replace(dtEDIHdr.Rows(0).Item("VendorName"), "'", "&#39;") & Chr(34) & ")' alt='Add a Vendor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/add.gif' name='imgNewVendorID' id='imgNewVendorID'/>")
					            End If
					        End If
					        
					        If Trim(dtEDIHdr.Rows(0).Item("VendorName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("VendorName") & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("Vendor")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>					
					<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:jsCallMasterForm('TEAM','01')">M R</a>&nbsp;
					</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questext2" valign="top">
						<asp:dropdownlist id="cboMR" runat="server" Height="22" Width="75%" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboMR.Visible And cboMR.Items.Count > 0 Then
					            Response.Write("<span class='questext2'>&nbsp;" & cboMR.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        Response.Write("<input type='hidden' name='hdMRID' id='hdMRID' value='" & Trim(dtEDIHdr.Rows(0).Item("MRID")) & "' />")

					        If intMode > 0 AndAlso Trim(dtEDIHdr.Rows(0).Item("MRID")) = "" Then
					            Response.Write("<img style='CURSOR: pointer' onclick='javascript:jsCallMasterForm(" & Chr(34) & "SUBT" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ")' alt='Add a MR' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/add.gif' name='imgNewMRID' id='imgNewMRID'/>")
					        End If

					        If Trim(dtEDIHdr.Rows(0).Item("MRName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("MRName") & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("MR")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
                   <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="top">&nbsp;Request Date&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questext2" valign="top">
					    <%
					        Response.Write(FrontObject.GetC1DateTextHTML("txtRequestDt", "hdRequestDt", CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterRequestDt"), 0), , intMode > 0, False, 0, True, "", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
					        
					        If Not IsDBNull(dtEDIHdr.Rows(0).Item("RequestDt")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("RequestDt"), 0, True, True) & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtSRHdr.Rows(0).Item("RqstDT"), 0, True, True) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
				</tr>

		        <!----------- Category, Product & Style No ------------------------------------------>
				<tr style="height: 22px">					
                    <td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questext2" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:jsCallMasterForm('015')">Category</a>&nbsp;
                    </td>
					<td width="38%" class="BorderRight BorderBottom questext2" valign="top">
					    <%						        
					        Response.Write("<input type='text' id='txtCategory' name='txtCategory' class='InputNoBorder AncHomePage' readonly value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterProductCategory")), "'", "&#39;") & "' style='cursor: pointer; width:75%'/>")
					        Response.Write("<input type='hidden' name='hdCategoryID' id='hdCategoryID' value='" & Trim(dtEDIHdr.Rows(0).Item("ProductCategoryID")) & "' />")
					        Response.Write("<input type='hidden' name='hdCategoryID2' id='hdCategoryID2' value='" & Trim(dtEDIHdr.Rows(0).Item("ProductCategoryID")) & "' />")
					        Response.Write("<input type='hidden' name='hdSubCategoryID' id='hdSubCategoryID' value='" & Trim(dtEDIHdr.Rows(0).Item("ProductSubCategoryID")) & "' />")
					        Response.Write("<input type='button' id='btnCategory' name='btnCategory' style='width:0px;height:0px; visibility:hidden' onclick='javascript:CategorySelected()' />")
					        
					        If intMode > 0 Then
					            Response.Write("<img style='CURSOR: pointer' onclick='jsOpenHelp(" & Chr(34) & "30" & Chr(34) & ", " & Chr(34) & "txtCategory" & Chr(34) & ", " & Chr(34) & "hdCategoryID" & Chr(34) & ", " & Chr(34) & "btnCategory" & Chr(34) & ")' alt='Select a Product Category' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgCategory' name='imgCategory'  />")
					            If Trim(dtEDIHdr.Rows(0).Item("ProductCategoryID")) = "" AndAlso Trim(dtEDIHdr.Rows(0).Item("ProductCategory")) <> "" Then
					                Response.Write("<img style='CURSOR: pointer' onclick='javascript:SaveCategoryDetails(" & Chr(34) & Replace(dtEDIHdr.Rows(0).Item("ProductCategory"), "'", "&#39;") & Chr(34) & ")' alt='Add an Category' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/add.gif' name='imgNewCategoryID' id='imgNewCategoryID'/>")
					            End If
					        End If
					        
					        If Trim(dtEDIHdr.Rows(0).Item("ProductCategory")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("ProductCategory") & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("CatgDescr")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
                                      
                    <td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questext2" valign="top">
                        &nbsp;<a class="AncHomePage" href="javascript:jsCallMasterForm('035')">Product</a>&nbsp;
                    </td>
					<td width="38%" class="BorderRight BorderBottom questext2" valign="top">
					    <%					        
					        Response.Write("<input type='text' id='txtProduct' name='txtProduct' class='InputNoBorder AncHomePage' readonly value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterProduct")), "'", "&#39;") & "' style='cursor: pointer; width:75%'/>")
					        Response.Write("<input type='hidden' name='hdProductID' id='hdProductID' value='" & Trim(dtEDIHdr.Rows(0).Item("ProductID")) & "' />")
					        Response.Write("<input type='hidden' name='hdProductID2' id='hdProductID2' value='" & Trim(dtEDIHdr.Rows(0).Item("ProductID")) & "' />")
					        Response.Write("<input type='button' id='btnProduct' name='btnProduct' style='width:0px;height:0px; visibility:hidden' onclick='javascript:ProductSelected()' />")
					        
					        If intMode > 0 Then
					            Response.Write("<img style='CURSOR: pointer' onclick='jsOpenProductHelp()' alt='Select a Product ' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' id='imgProduct' name='imgProduct' />")
					       
					            If Trim(dtEDIHdr.Rows(0).Item("ProductID")) = "" AndAlso Trim(dtEDIHdr.Rows(0).Item("Product")) <> "" Then
					                Response.Write("<img style='CURSOR: pointer;display:" & IIf(Trim(dtEDIHdr.Rows(0).Item("ProductCategoryID")) <> "", "", "none") & "' onclick='javascript:SaveProductDetails(" & Chr(34) & Replace(dtEDIHdr.Rows(0).Item("Product"), "'", "&#39;") & Chr(34) & ")' alt='Add a Product' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/add.gif' name='imgNewProductID' id='imgNewProductID'/>")
					            End If
					        End If
					        
					        If Trim(dtEDIHdr.Rows(0).Item("Product")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("Product") & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("Product")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>

                    <td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questext2" valign="top">&nbsp;<a class="AncHomePage" href="javascript:jsCallMasterForm('SET')">Style No.</a>&nbsp;</td>
					<td width="40%" class="BorderRight BorderBottom questext2" valign="top">
					    <%					        
					        Response.Write("<input type='text' id='txtClientItemCode' name='txtClientItemCode' maxlength='100' value='" & Replace(dtEDIHdr.Rows(0).Item("MasterItemCode"), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='cursor: pointer; width:75%;' onclick='javascript:OpenItemEntry()' />")
					        Response.Write("<input type='hidden' name='hdSRItemID' id='hdSRItemID' value='" & Trim(dtEDIHdr.Rows(0).Item("SRItemID")) & "' />")
					        Response.Write("<input type='button' id='btnClientItemCode' name='btnClientItemCode' style='width:0px;height:0px; visibility:hidden' onclick=javascript:SetNewImage('SRItemID') />")

					        If intMode > 0 Then
					            Response.Write("<img style='CURSOR: pointer' onclick='jsOpenItem()' alt='Select a Style' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgItem' id='imgItem' />")
					            
					            If Trim(dtEDIHdr.Rows(0).Item("SRItemID")) = "" AndAlso Trim(dtEDIHdr.Rows(0).Item("ClientItemCode")) <> "" Then
					                Response.Write("<img style='CURSOR: pointer;display:" & IIf(Trim(dtEDIHdr.Rows(0).Item("ProductID")) <> "", "", "none") & "' onclick='SaveItem(" & Chr(34) & Replace(dtEDIHdr.Rows(0).Item("ClientItemCode"), "'", "&#39;") & Chr(34) & ")' alt='Add a Style' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/add.gif' name='imgNewSRItemID' id='imgNewSRItemID'  />")
					            End If
					        End If
					        
					        If Trim(dtEDIHdr.Rows(0).Item("ClientItemCode")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("ClientItemCode") & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("IntroCode")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>

				</tr>
                		        
		        <!----------- Price, Received Dt & Vendor Dt ------------------------------------->
				<tr style="height: 22px">
                   <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="top">&nbsp;Price&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questext2" valign="top">
					    <%
					        Response.Write("<input id='txtPrice' name='txtPrice' type='text' value='" & Val(dtEDIHdr.Rows(0).Item("MasterPrice")) & "' onblur='checkNumeric(this,0)' " & IIf(intMode > 0, "", " readOnly ") & " class='InputBorder' style='width:90px' TabIndex='3' />")
					        If Not Val(dtEDIHdr.Rows(0).Item("MasterPrice")) > 0 Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Val(dtEDIHdr.Rows(0).Item("MasterPrice")) & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Val(dtSRHdr.Rows(0).Item("SmplCost")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="top">&nbsp;Required By&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questext2" valign="top">
					    <%
					        Response.Write(FrontObject.GetC1DateTextHTML("txtReceivedDt", "hdReceivedDt", CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterReceivedDt"), 0), , intMode > 0, False, 0, True, "", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))

					        If Not IsDBNull(dtEDIHdr.Rows(0).Item("ReceivedDt")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ReceivedDt"), 0, True, True) & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtSRHdr.Rows(0).Item("RecvdDt"), 0, True, True) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="top">&nbsp;Vendor Target Date&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questext2" valign="top">
					    <%
					        Response.Write(FrontObject.GetC1DateTextHTML("txtVendorDt", "hdVendorDt", CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterVendorDt"), 0), , intMode > 0, False, 0, True, "", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))

					        If Not IsDBNull(dtEDIHdr.Rows(0).Item("VendorDt")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("VendorDt"), 0, True, True) & "&nbsp;</span>")
					        If dtSRHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtSRHdr.Rows(0).Item("VendorTargetDt"), 0, True, True) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
				</tr>

                <!----------- Existing Sample --------------------------------------------------------->
                <tr style="height: 22px">
                    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top" align="left">&nbsp;Existing Sample&nbsp;</td>
					<td colspan='5' width="98%" nowrap class="BorderRight BorderBottom questions" valign="top" align="left">
					    <%
					       If dtSRHdr.Rows.Count > 0 Then
					            strValue = IIf(dtSRHdr.Rows(0).Item("Status") = "65", "Closed", IIf(dtSRHdr.Rows(0).Item("Status") = "50", "Cancel", IIf(dtSRHdr.Rows(0).Item("Status") = "20", "On Hold", "")))
					            Response.Write("&nbsp;<a class='Green' href='javascript:jsCallMasterForm(" & Chr(34) & "SRE" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) & Chr(34) & ")'>")
					            Response.Write("" & FrontObject.removeZeros(dtEDIHdr.Rows(0).Item("SampleRequestID"), 3) & "</a>")
					            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & strValue & "</sup></span>")

					            Response.Write("<br /><input type='checkbox' name='chkNewSR' id='chkNewSR' value='1' " & IIf(intMode > 0, "", " disabled") & " " & IIf(dtEDIHdr.Rows(0).Item("NewSR") > 0, " checked ", "") & " />")
					            If intMode > 0 Then Response.Write("&nbsp;<a class='questext' href=javascript:SetCheckBoxByID('chkNewSR'); >")
					            Response.Write("Mark it NEW</a>")
					        Else
					            Response.Write("&nbsp;<span class='ErrorMessage Bold'>New SR</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("NewSampleRequestID")) <> "" Then
					            Response.Write("<br />&nbsp;<span class='questions'>Saved to:</span>")
					            Response.Write("&nbsp;<a class='ErrorMessage Bold' href='javascript:jsCallMasterForm(" & Chr(34) & "SRE" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("NewSampleRequestID")) & Chr(34) & ")'>")
					            Response.Write("" & FrontObject.removeZeros(dtEDIHdr.Rows(0).Item("NewSampleRequestID"), 3) & "</a>")
					        End If
                        %>
					&nbsp;</td>
                 </tr>

			</table>
			<!--===============================================================================================-->


			<!--===== Description =============================================================================-->
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
             <tr class="silver" style="height:22">
				    <td nowrap align="left" colspan="5">
				        <a id="A2" class="questext2 Bold SmallCaps" href="#Top">&nbsp;Description</a>
			   	    </td>
				    <td align="right" valign="middle">&nbsp;&nbsp;<a href="#Top" class="AncHomePage XXSmall">Top</a>&nbsp;</td>
			    </tr>
                <tr>
					<td colspan="6" class="BorderLeft BorderRight BorderBottom" width="100%" valign="top">
						<%
						    Response.Write("<textarea id='txtDescription' name='txtDescription' "& IIf(intMode > 0, "", " readonly ") &" rows='5' class='inputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' >" & Replace(IIf(Trim(dtEDIHdr.Rows(0).Item("MasterDescription")) = "", Trim(dtEDIHdr.Rows(0).Item("Description")), dtEDIHdr.Rows(0).Item("MasterDescription")), "'", "&#039;") & "</textarea>")
                        %>
					</td>
				</tr>

                <%
                    If Trim(dtEDIHdr.Rows(0).Item("Description")) <> "" Then
                        Response.Write("<tr><td colspan='6' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
                        Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("Description")) & "&nbsp;</span></td>")
                        Response.Write("</tr>")
                    End If
                    
			        If dtSRHdr.Rows.Count > 0 Then
                        If Trim(dtSRHdr.Rows(0).Item("ItemDescr")) <> "" Then
                            Response.Write("<tr><td colspan='6' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
                            Response.Write("<span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("ItemDescr")) & "&nbsp;</span></td>")
                            Response.Write("</tr>")
                        End If
                    End If
               %>

				   			    <tr> <td style="NinePX">&nbsp;</td></tr>
			    <tr class="silver" style="height:22">
				    <td nowrap align="left" colspan="5">
				        <a id="A1" class="questext2 Bold SmallCaps" href="#Top">&nbsp;Buyer Comments</a>
			   	    </td>
				    <td align="right" valign="middle">&nbsp;&nbsp;<a href="#Top" class="AncHomePage XXSmall">Top</a>&nbsp;</td>
			    </tr>

                <tr>
					<td colspan="6" class="BorderLeft BorderRight BorderBottom" width="100%" valign="Top">
						<%
						    Response.Write("<textarea id='txtComments' name='txtComments' TabIndex='89' rows='5' class='inputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' >" & Replace(IIf(Trim(dtEDIHdr.Rows(0).Item("MasterComments")) = "", Trim(dtEDIHdr.Rows(0).Item("Comments")), dtEDIHdr.Rows(0).Item("MasterComments")), "'", "&#039;") & "</textarea>")
                        %>					
					</td>
				</tr>
			    <%
			        If Trim(dtEDIHdr.Rows(0).Item("Comments")) <> "" Then
			            Response.Write("<tr><td colspan='6' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
			            Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("Comments")) & "&nbsp;</span></td>")
			            Response.Write("</tr>")
			        End If
			        If dtSRHdr.Rows.Count > 0 Then
			            If Trim(dtSRHdr.Rows(0).Item("SRComment")) <> "" Then
			                Response.Write("<tr><td colspan='6' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
			                Response.Write("<span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("SRComment")) & "&nbsp;</span></td>")
			                Response.Write("</tr>")
			            End If
			        End If
			        
			        DisplayImages()
			    %>
			</table>
			<!--===============================================================================================-->
		   	<table cellpadding="0" cellspacing="0" width="100%" border="0">
				<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>
				<tr>
					<td class="BorderPageBottom silver XXSmall Italic" style="height:20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<td class="BorderPageBottom silver XXSmall Italic" align='right'>All dates are in dd/MMM/yyyy Format&nbsp;</td>
				</tr>
			</table>	
			
             <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>

		    <!-- ----------------------------------------------------------------------- -->
        </form>
	</body>
</html>
