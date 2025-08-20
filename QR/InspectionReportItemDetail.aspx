<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Project.master" Inherits="BuyerEaseBH.InspectionReportItemDetail" CodeFile="InspectionReportItemDetail.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
<link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
<table cellpadding="1" cellspacing="0" width="100%" border="0">
	<tr class='GroupHead' style="height:22">
		<td  nowrap id ="tdTopHeader" name = "tdTopHeader" runat ="server" align="left" colspan="5" class = "GroupHead"></td>
		<td noWrap align="right">
			<input type='button' id='btnbck' name='btnbck' value='<%=DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99")%>' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:CloseME()'/>&nbsp;
		</td>
	</tr>

    <tr style="height:26">
		<td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
			<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
		</td>
		<td nowrap align="right" colspan="4" class="BorderRight BorderBottom">
			<input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 20px" onclick="javascript:btnSubmit_onclick1();" />
            <input type="submit" name="btnDelete" id="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" />
            <%  If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then Response.Write("<input type='button' id='btnTab' name='btnTab' value='" & IIf(IsTabView = 0, "Tab View", "Classic View") & "' onclick='SetTabViewConfig(" & Chr(34) & "INSPITEMDETAILS" & Chr(34) & ",this);' class='InputButtonBorder XXSmall' style='width:80px; height:20px; margin-right: 4px;' />")
                Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
				%>
		</td>
	</tr>
</table>
<%  DisplayQRHdr()
    
    ' BindDropDown()
    
    %>


<script type="text/javascript" language="javascript">
   
    function jsFabricInspectionAdd1(a) {
        var table = document.getElementById("InspectionReportEntry1_FabricInspection_Table");
        var table2 = document.getElementById("InspectionReportEntry1_FabricInspection_Table").rows.length;
        var row1 = document.getElementById("tab_2");
        var clone = row1.cloneNode(true);
        clone.id = "tab_" + (table2);
       table.appendChild(clone);
        var table1 = document.getElementById("InspectionReportEntry1_FabricInspection_Table").rows.length;
        var i = 0;
        for (i = 2; i <= table1; i++) {
            var row = document.getElementById("tab_" + i);
            row.cells[0].innerHTML = i - 1;
        }
    }

//    function btnSubmit_onclick1() {
//        alert('call');
//        var x1 = document.getElementById("InspectionReportEntry_DefectList_Table").rows.length; ;
//        alert(x1);
//        var i = 0;
//        for (i = 0; i < x1; i++) {
//            var c1 = document.getElementById("'cboLining_" + i);
//            var t1 = document.getElementById("'txtInspectionReportEntry_DefectList_Remark_" + i);
//            var c2 = c1.value;
//            if (c2 == 0 && t1.value.length <= 0) {
//                alert('Please Fill The Remarks !!!');
//                t1.focus();
//                return false;
//            }
//        }
//        alert('Must Select Roll To Be Process !!! ');
//        return;
//    }

    function count_Rolls(a) {
        //alert('work');
        var table1 = document.getElementById("InspectionReportEntry1_FabricInspection_Table").rows.length;
        //alert(table1);
        var i = 0;
        var count = 0;
        for (i = 2; i <= table1; i++) {
            var row = document.getElementById("tab_" + i);
            //alert(row.id);
            var chk1 = document.getElementById("chkOption6_" + i);
            //alert(chk1.type);
            if (chk1 != null) {
                if (chk1.checked == true) {
                    count++;
                    alert(count);
                }
            }
            var Hidden_Row = document.getElementById("txtHiddenRow_" + i);
            if (Hidden_Row != null) {
                var x1 = document.getElementById("txtSRno_" + i).value;
                var x2 = document.getElementById("DEFECT_" + i).value;
                var x3 = document.getElementById("txtRollNo_" + i).value;
                var x4 = ((document.getElementById("chkOption1_" + i).checked == true) ? '1' : '0');
                var x5 = document.getElementById("txt_opt1_" + i).value;
                var x6 = ((document.getElementById("chkOption2_" + i).checked == true) ? '1' : '0');
                var x7 = document.getElementById("txt_opt2_" + i).value;
                var x8 = ((document.getElementById("chkOption3_" + i).checked == true) ? '1' : '0');
                var x9 = document.getElementById("txt_opt3_" + i).value;
                var x10 = ((document.getElementById("chkOption4_" + i).checked == true) ? '1' : '0');
                var x11 = document.getElementById("txt_opt4_" + i).value;
                var x12 = ((document.getElementById("chkOption5_" + i).checked == true) ? '1' : '0');
                var x13 = document.getElementById("txt_opt5_" + i).value;
                var x14 = document.getElementById("txt_Total_" + i).value;
                var x15 = document.getElementById("txtRemarksRoll_" + i).value;
                Hidden_Row.value = x1 + '~' + x2 + '~' + x3 + '~' + x4 + '~' + x5 + '~' + x6 + '~' + x7 + '~' + x8 + '~' + x9 + '~' + x10 + '~' + x11 + '~' + x12 + '~' + x13 + '~' + x14 + '~' + x15
                alert(Hidden_Row.value);
            }
        }
        // alert(count);
        var output = document.getElementById("txtRollInspected");
        alert(output);
        output.value = count;
        var roll = document.getElementById("Select_Fabric_Roll");
        if (count <= 0) {
            alert(roll.value);
            roll.value = 0;
        }
        else {
            roll.value = 1;
        }
    }
    function count_Points(a) {
        //alert('work');
        var table1 = document.getElementById("InspectionReportEntry1_FabricInspection_Table").rows.length;
        //alert(table1);
        var i = 0;
        var total_n = 0;
        for (i = 2; i <= table1; i++) {
            var row = document.getElementById("tab_" + i);
            total_n = 0;
            var chk1 = document.getElementById("chkOption1_" + i);
            var chk2 = document.getElementById("chkOption2_" + i);
            var chk3 = document.getElementById("chkOption3_" + i);
            var chk4 = document.getElementById("chkOption4_" + i);
            var chk5 = document.getElementById("chkOption5_" + i);

            var txt1 = document.getElementById("txt_opt1_" + i);
            var txt2 = document.getElementById("txt_opt2_" + i);
            var txt3 = document.getElementById("txt_opt3_" + i);
            var txt4 = document.getElementById("txt_opt4_" + i);
            var txt5 = document.getElementById("txt_opt5_" + i);

            var total = document.getElementById("txt_Total_" + i);

            if (chk1 != null) {
                if (chk1.checked == true) {
                    total_n =parseInt(total_n) + parseInt(txt1.value);
                }
            }
            if (chk2 != null) {
                if (chk2.checked == true) {
                    total_n =parseInt(total_n) + parseInt(txt2.value);
                }
            }
            if (chk3 != null) {
                if (chk3.checked == true) {
                    total_n = parseInt(total_n) + parseInt(txt3.value);
                }
            }
            if (chk4 != null) {
                if (chk4.checked == true) {
                    total_n = parseInt(total_n) + parseInt(txt4.value);
                }
            }
            if (chk5 != null) {
                if (chk5.checked == true) {
                    total_n = parseInt(total_n) + parseInt(txt5.value);
                }
            }
           // alert(total_n);
            //alert(total.type);
            if (total != null) {
                total.value = parseInt(total_n);
            }
        }
        // alert(count);
       
    }

    

</script>

<!--===== TabList Div =====================================================================================-->
<div style="padding:0 4px 0 4px;">

    <table border="0" cellpadding="0" cellspacing="0" width="100%" >
        <tr>
         <td class="tablistWrapper" >
            <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                <ul id="tabUL1">                                
                    <li><a id = "exHdrQRItemDetails_QtyDetails_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_QtyDetails')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~200")) %></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_PackagingAppearanceAndLabeling_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_PackagingAppearanceAndLabeling')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~150")) %></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_PackagingMeasurementWeightQuantity_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_PackagingMeasurementWeightQuantity')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~151"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_Barcodes_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_Barcodes')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~152"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_On_Site_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_On_Site')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~155"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_WorkManShip_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_WorkManShip')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~241"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_SamplePurpose_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_SamplePurpose')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~243"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_ItemMeasurement_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_ItemMeasurement')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~244"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_Enclosure_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_Enclosure')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~17")) %></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_TestReport_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_TestReport')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~154"))%></strong></a></li>
                    <li><a id = "exHdrQRInspectionHistory_a" onclick="MakeMeSelected(this.id,'exHdrQRInspectionHistory')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~254"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_QRParam_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_QRParam')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~12"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_QRFitness_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_QRFitness')"; ><strong>Check Fitness</strong></a></li>
                    <li><a id = "exHdrQRItemDetails_ProdSpecs_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_ProdSpecs')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~257"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_MoreParameters_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_MoreParameters')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158")) %></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_FabricInspection_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_FabricInspection')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~259"))%></strong></a></li>
                    <li><a id = "exHdrQRItemDetails_Digitals_a" onclick="MakeMeSelected(this.id,'exHdrQRItemDetails_Digitals')"; ><strong><%Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~261")) %></strong></a></li>
                </ul>
            </div>
         </td>
         <td class="scrollBtnContainer" align="left" style="display:none;" valign="bottom"> 
            <span class="exHdrbtnScrollLeft" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','left')"></span>
            <span class="exHdrbtnScrollRight" style="display:none;" onmousedown="javascript:scrollTab('tabUL1','right')"></span>
        </td>                    
       </tr>

    </table>
</div>
<!--===== TabList Container Div Start =====================================================================-->
<div class="tablistContainer"  style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>" >
<%     ' added by vijay
   
    If (InspectionStatus = True) And ActivityID = "SYS0000011" Then
        DisplayQRItemDetails_QuantityDetails()
        DisplayQRFabricStatus()
        DisplayQRItemDetails_DefectList() ' Added By Amit Tiwari
       
    Else
        'DisplayQRItemDeatils_Production()
        'DisplayQRItemDeatils_CheckFitnessforPurpose()
        DisplayQRItemDetails_QuantityDetails()
        DisplayQRItemDetails_PackagingAppearance()
        DisplayQRItemDetails_PackagingMeasurement()
        DisplayQRItemDetails_Barcodes()
        DisplayQRItemDetails_OnSiteTest()
        DisplayQRItemDetails_Workmanship()
        DisplayQRItemDetails_SamplePurpose()
        DisplayQRItemDetails_ItemMeasurement()
        DisplayQRItemDetails_Enclosure()
        DisplayQRItemDetails_TestReport()
        DisplayQRInspectionHistory()
        DisplayQRParamDetails()
        DisplayQRFitnessDetails()
        DisplayQRItemDetails_ProductSpecification()
        DisplayQRItemDetails_MoreParameters()
        DisplayQRItemDetails_FabricInspection()
        DisplayQRItemDetails_DigitalImage()
    End If
   
    %>
<!--===== TabList Container Div Close =============================================================-->
</div>
<!--===============================================================================================-->
  
   <% 
    Response.Write("<table cellpadding='0' cellspacing='0' width='100%' border='0'>")
    Response.Write("<tr>")
    Response.Write("<td class='BorderPageTop XXSmall Italic' height='20'>&nbsp;</td>")
    Response.Write("<td class='BorderPageTop XXSmall Italic' align=right>")
    Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
    Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction(true)' style='display:none' />")
       Response.Write("<input type='submit' id='btnRefreshFromChild' name='btnRefreshFromChild' style='visibility: hidden' />")
       Response.Write("<input type='hidden' id='hdPalletQty' name='hdPalletQty' value='" & Val(dtQRItemHdr.Rows(0)("PKG_Me_Pallet_SpecificationQty")) & "' />")
       Response.Write("<input type='hidden' id='hdMasterQty' name='hdMasterQty'  value='" & Val(dtQRItemHdr.Rows(0)("PKG_Me_Master_SpecificationQty")) & "' />")
       Response.Write("<input type='hidden' id='hInnerQty' name='hInnerQty'  value='" & Val(dtQRItemHdr.Rows(0)("PKG_Me_Inner_SpecificationQty")) & "' />")
       Response.Write("<input type='hidden' id='hdUnitQty' name='hdUnitQty'  value='" & Val(dtQRItemHdr.Rows(0)("PKG_Me_Master_SpecificationQty")) & "' />")
    Response.Write("</td>")
    Response.Write("</tr>")
    Response.Write("</table>")
   %>

    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl1" runat="server" StartPosition="Manual" AllowMove="True"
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
         <ContentTemplate>
           <table  width="100%" cellspacing='0' cellpadding='1'  border='0'>
           <tr><td name='tblFindings' align='center' id='tblFindings' valign='top'></td></tr>        
          </table>
        </ContentTemplate>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
</asp:Content>


