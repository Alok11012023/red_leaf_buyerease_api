<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MRPTranx" CodeFile="MRPTranx.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <div id="Div1" runat="server">
        <script language="javascript">  
     

      function jsOpenMRPMaterialHelp(sHelpID, txtText, txtID, btnID,intHelpType, sSearchOn, iFieldIndex, iSelectionType, sMoreCriteria, iShowCheckBox, sAddONReturnValue) {
    var sURL, sParam = '',InputmaterialIDs,InputmaterialDsc;
    if (sHelpID == undefined || sHelpID == null || IsBlank(sHelpID)) return;
    if (txtText == undefined || txtText == null) txtText = '';
    if (txtID == undefined || txtID == null) txtID = '';
    if (btnID == undefined || btnID == null) btnID = '';
    if (sSearchOn == undefined || sSearchOn == null) sSearchOn = '';
    if (iFieldIndex == undefined || iFieldIndex == null || getInteger(iFieldIndex) < 0) iFieldIndex = -1;
    if (iSelectionType == undefined || iSelectionType == null || getInteger(iSelectionType) < 1) iSelectionType = 1;
    if (sMoreCriteria == undefined || sMoreCriteria == null) sMoreCriteria = '';
    if (iShowCheckBox == undefined || iShowCheckBox == null) iShowCheckBox = 0;
    if (sAddONReturnValue == undefined || sAddONReturnValue == null) sAddONReturnValue = '';
        sSearchOn = jsFixURL(sSearchOn, false);
    if (IsBlank(GetValueByID('hdNewInputMaterialDsc')))
    {     sParam = "HelpNo=" + sHelpID + "&IdField=" + txtID + "&TextField=" + txtText + "&ButtonOnSelction=" + btnID + ""
        + "&TextAlso=T&HelpType=" + intHelpType + "&SelectedIDs=<%=strMaterialsID %>&SelectedDsc=<%=strMaterialsDsc %>&FieldIndex=" + iFieldIndex + "&SearchOn=" + sSearchOn + "&SelectionType=" + iSelectionType + ""
        + "&MoreCriteria=" + sMoreCriteria + "&ShowCheckBox=" + getInteger(iShowCheckBox) + "&AddONReturnValue=" + sAddONReturnValue + "";
        SetValueByID('hdNewInputMaterialIDs', '', '<%=strMaterialsID%>');
        SetValueByID('hdNewInputMaterialDsc', '', '<%=strMaterialsDsc %>');
    }
    else { 
    InputmaterialIDs=GetValueByID('hdNewInputMaterialIDs');
    InputmaterialDsc=GetValueByID('hdNewInputMaterialDsc');
     sParam = "HelpNo=" + sHelpID + "&IdField=" + txtID + "&TextField=" + txtText + "&ButtonOnSelction=" + btnID + ""
        + "&TextAlso=T&HelpType=" + intHelpType + "&SelectedIDs="+InputmaterialIDs+"&SelectedDsc="+InputmaterialDsc+"&FieldIndex=" + iFieldIndex + "&SearchOn=" + sSearchOn + "&SelectionType=" + iSelectionType + ""
        + "&MoreCriteria=" + sMoreCriteria + "&ShowCheckBox=" + getInteger(iShowCheckBox) + "&AddONReturnValue=" + sAddONReturnValue + "";
    }

    OpenFormParamEx(jRootPath+'/MRP/MRPMaterialHelp.aspx', sParam, "_blank", "toolbar=no, status=yes, scrollbars=yes", 0);
  }
        function selectDate(jDateType, jDateValue, jIdx)
        {
            var rdObj = eval('document.Form1.rdDt' + jDateType);
            if(rdObj != null && rdObj[jIdx] != null) rdObj = rdObj[jIdx];
            if(rdObj != null) rdObj.checked = true;
            
            if(jDateType==1)
                    {
                        document.Form1.txtEndDt.value = jDateValue;
                        document.Form1.hdEndDt.value = document.Form1.txtEndDt.value;
                    }
                else
                    {
                        document.Form1.txtStartDt.value = jDateValue;
                        document.Form1.hdStartDt.value = document.Form1.txtStartDt.value;
                    }
        }

    	function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VEN' :     // Vendor
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'COENTRY' :     // Company
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=90&OptionId=301087000&AssociateTypeID=91&AssoType=91&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEM' :     // Team
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'LR' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	
                   case 'ITEM' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'SET':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=" + jRowID + "","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'BPO':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'POI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				break;	           	
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }

    function CallSampleDtlForm(sType)
	{
        if (AjaxObj == null) return;       
        if(IsBlank(GetValueByID('hdSetSampleIDs'))) return;

        var strSampleID, arrIDs, strMsg, i, aRows,iSelectionType;
//        var tableBody = Material_Table.getElementsByTagName("tbody").item(0);
//        var TotalRows = tableBody.rows.length-1;
        if(sType==3)
         iSelectionType=3;
         else
          iSelectionType=2;
        strSampleID = GetValueByID('hdSetSampleIDs');
        SetValueByID('hdSetSampleIDs', '', '');

		arrIDs = strSampleID.split("|");
        if(arrIDs.length < 1 || IsBlank(arrIDs[0])) return;

        strMsg = MRPTranx.AddSelectedItem(arrIDs[0], iSelectionType).value;
        if(strMsg == null || IsBlank(strMsg)) return;

        aRows = strMsg.split(')ROW(');
        for (i = 0; i < aRows.length; i++) {
            eval(aRows[i]);
        }      
	}

    function AddFromItem(ItemID_colorID) {
         if (AjaxObj == null) return;
         var strMsg = '', i, aRows, xarr, copyFrom;

         xarr = ItemID_colorID.split('|');
         if(xarr.length < 1 || IsBlank(xarr[0])) return;

         copyFrom = GetValueByID('hdCopyMRPFrom');
         if (copyFrom == undefined || IsBlank(copyFrom))
            copyFrom = 1;
         strMsg = MRPTranx.AddSelectedItem(xarr[0],copyFrom).value;
         if(strMsg == null || IsBlank(strMsg)) return;
         aRows = strMsg.split(')ROW(');

         for (i = 0; i < aRows.length; i++) {
                eval(aRows[i]);
         }        
    }
    
                
        function CalcItemCBMFromOPQty(jCalledFrom) 
            {
                if(jCalledFrom==1) OnChangeMasterPackCBM();
                if(jCalledFrom==2) document.Form1.txtOQty.value = getNumeric(document.Form1.txtOQty.value);

                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) > 0 Then
                        Response.Write("var jCBM=0;" & vbNewLine)
                        Response.Write("if(getNumeric(document.Form1.txtOQty.value) > 0)" & vbNewLine)
                            Response.Write("jCBM = getNumeric(document.Form1.txtOCBM.value) / getNumeric(document.Form1.txtOQty.value);" & vbNewLine)
                        Response.Write("document.Form1.txtCBM.value = roundfloat(jCBM,4);" & vbNewLine)
                    End If
                %>
                if(jCalledFrom==2) OnLoadabilityRowQtyChange(document.Form1.txtOQty, 'txtOPQtyContainer')
            }

        function OnChangeMasterPackCBM()
            {
                document.Form1.txtOCBM.value = getNumeric(document.Form1.txtOCBM.value);
                if(getNumeric(document.Form1.txtOCBM.value) <= 0) CalcMasterPackCBM();
            }
        function CalcMasterPackCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtOPDimn0 == null || document.Form1.txtOPDimn1 == null || document.Form1.txtOPDimn2 == null) return;
			    
			    document.Form1.txtOPDimn0.value = getNumeric(document.Form1.txtOPDimn0.value);
			    document.Form1.txtOPDimn1.value = getNumeric(document.Form1.txtOPDimn1.value);
			    document.Form1.txtOPDimn2.value = getNumeric(document.Form1.txtOPDimn2.value);

			    jCBM = getNumeric(document.Form1.txtOPDimn0.value) * getNumeric(document.Form1.txtOPDimn1.value) * getNumeric(document.Form1.txtOPDimn2.value);
                if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54)
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtOCBM.value = roundfloat(jCBM,4);
                document.Form1.txtODescr.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtOPDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtOPDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtOPDimn2.value);

                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) > 0 Then
			            Response.Write("CalcItemCBMFromOPQty(0);" & vbNewLine)
                    End If
                %>

                <% If intPackCalculation > 0 Then %>
                        UpdateMaterialCBM(1);
                <% End If %>  
			}

        function OnChangeItemCBM()
            {
                document.Form1.txtCBM.value = getNumeric(document.Form1.txtCBM.value);
                if(getNumeric(document.Form1.txtCBM.value) <= 0)
                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) > 0 Then
			            Response.Write("CalcItemCBMFromOPQty(0);" & vbNewLine)
                    Else
                        Response.Write("CalcItemCBM();" & vbNewLine)
                    End If
                %>
            }
	
        function OnChangeItemMargin()
            {
                var iMargin0 = 0, iMargin1 = 0, iMargin2 = 0, IDimn0 = 0, IDimn1 = 0, IDimn2 = 0;
                iMargin0 = getNumeric(GetValueByID('txtIPMargin0'));
                iMargin1 = getNumeric(GetValueByID('txtIPMargin1'));
                iMargin2 = getNumeric(GetValueByID('txtIPMargin2'));

                SetValueByID('txtIPMargin0', '', iMargin0);
                SetValueByID('txtIPMargin1', '', iMargin1);
                SetValueByID('txtIPMargin2', '', iMargin2);

                IDimn0 = getNumeric(GetValueByID('txtIDimn0'));
                IDimn1 = getNumeric(GetValueByID('txtIDimn1'));
                IDimn2 = getNumeric(GetValueByID('txtIDimn2'));

                SetValueByID('txtIPDimn0', '', iMargin0 + IDimn0);
                SetValueByID('txtIPDimn1', '', iMargin1 + IDimn1);
                SetValueByID('txtIPDimn2', '', iMargin2 + IDimn2);

                SetValueByID('txtIPMargin', '', 0 +'x'+ iMargin0 +'x'+ iMargin1 +'x'+ iMargin2);
                
                //OnChangeInnerPackCBM()
                CalcInnerPackCBM();

                OnChangeInnerPackMargin()
            }

            function OnChangeInnerPackMargin()
            {
                var iMargin0 = 0, iMargin1 = 0, iMargin2 = 0, IDimn0 = 0, IDimn1 = 0, IDimn2 = 0, iIPNo0 = 0, iIPNo1 = 0, iIPNo2 = 0;
                IDimn0 = getNumeric(GetValueByID('txtIPDimn0'));
                IDimn1 = getNumeric(GetValueByID('txtIPDimn1'));
                IDimn2 = getNumeric(GetValueByID('txtIPDimn2'));

                iMargin0 = getNumeric(GetValueByID('txtOPMargin0'));
                iMargin1 = getNumeric(GetValueByID('txtOPMargin1'));
                iMargin2 = getNumeric(GetValueByID('txtOPMargin2'));

                SetValueByID('txtOPMargin0', '', iMargin0);
                SetValueByID('txtOPMargin1', '', iMargin1);
                SetValueByID('txtOPMargin2', '', iMargin2);

                iIPNo0 = getNumeric(GetValueByID('txtIPNo0'));
                iIPNo1 = getNumeric(GetValueByID('txtIPNo1'));
                iIPNo2 = getNumeric(GetValueByID('txtIPNo2'));

                SetValueByID('txtIPNo0', '', iIPNo0);
                SetValueByID('txtIPNo1', '', iIPNo1);
                SetValueByID('txtIPNo2', '', iIPNo2);               

                SetValueByID('txtOPDimn0', '', iMargin0 + (IDimn0 * iIPNo0));
                SetValueByID('txtOPDimn1', '', iMargin1 + (IDimn1 * iIPNo1));
                SetValueByID('txtOPDimn2', '', iMargin2 + (IDimn2 * iIPNo2));

                SetValueByID('txtIPNo', '', 0 +'x'+ iIPNo0 +'x'+ iIPNo1 +'x'+ iIPNo2);
                SetValueByID('txtOPMargin', '', 0 +'x'+ iMargin0 +'x'+ iMargin1 +'x'+ iMargin2);

                //OnChangeMasterPackCBM()
                CalcMasterPackCBM()
            }

        function CalcItemCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtIDimn0 == null || document.Form1.txtIDimn1 == null || document.Form1.txtIDimn2 == null) return;
			    
			    document.Form1.txtIDimn0.value = getNumeric(document.Form1.txtIDimn0.value);
			    document.Form1.txtIDimn1.value = getNumeric(document.Form1.txtIDimn1.value);
			    document.Form1.txtIDimn2.value = getNumeric(document.Form1.txtIDimn2.value);

                <% 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~49")) = 0 Then
			            Response.Write("jCBM = getNumeric(document.Form1.txtIDimn0.value) * getNumeric(document.Form1.txtIDimn1.value) * getNumeric(document.Form1.txtIDimn2.value);" & vbNewLine)
                        Response.Write("if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54);" & vbNewLine)
                        Response.Write("jCBM = jCBM / (100*100*100);" & vbNewLine)
                        Response.Write("document.Form1.txtCBM.value = roundfloat(jCBM,4);" & vbNewLine)
                    End If
                %>

                document.Form1.txtIDimn.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtIDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtIDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtIDimn2.value);

                    <% If intPackCalculation > 0 Then %>
                        OnChangeItemMargin();
                    <% End If %>                
			}

        function OnChangeSmplCBM()
            {
                document.Form1.txtSmplCBM.value = getNumeric(document.Form1.txtSmplCBM.value);
                if(getNumeric(document.Form1.txtSmplCBM.value) <= 0) CalcSmplCBM();
            }
			
        function CalcSmplCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtSmplDimn0 == null || document.Form1.txtSmplDimn1 == null || document.Form1.txtSmplDimn2 == null) return;
			    
			    document.Form1.txtSmplDimn0.value = getNumeric(document.Form1.txtSmplDimn0.value);
			    document.Form1.txtSmplDimn1.value = getNumeric(document.Form1.txtSmplDimn1.value);
			    document.Form1.txtSmplDimn2.value = getNumeric(document.Form1.txtSmplDimn2.value);

	            jCBM = getNumeric(document.Form1.txtSmplDimn0.value) * getNumeric(document.Form1.txtSmplDimn1.value) * getNumeric(document.Form1.txtSmplDimn2.value);
                if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54);
                jCBM = jCBM / (100*100*100);
                document.Form1.txtSmplCBM.value = roundfloat(jCBM,4);

                document.Form1.txtSmplDimn.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtSmplDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtSmplDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtSmplDimn2.value);
			}
			
        function OnChangeInnerPackCBM()
            {
                document.Form1.txtICBM.value = getNumeric(document.Form1.txtICBM.value);
                if(getNumeric(document.Form1.txtICBM.value) <= 0) CalcInnerPackCBM();
            }
        function CalcInnerPackCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtIPDimn0 == null || document.Form1.txtIPDimn1 == null || document.Form1.txtIPDimn2 == null) return;
			    
			    document.Form1.txtIPDimn0.value = getNumeric(document.Form1.txtIPDimn0.value);
			    document.Form1.txtIPDimn1.value = getNumeric(document.Form1.txtIPDimn1.value);
			    document.Form1.txtIPDimn2.value = getNumeric(document.Form1.txtIPDimn2.value);

			    jCBM = getNumeric(document.Form1.txtIPDimn0.value) * getNumeric(document.Form1.txtIPDimn1.value) * getNumeric(document.Form1.txtIPDimn2.value);
                if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54)
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtICBM.value = roundfloat(jCBM,4);
                document.Form1.txtIPDimn.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtIPDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtIPDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtIPDimn2.value);
                <% If intPackCalculation > 0 Then %>
                    UpdateMaterialCBM(0);
                <% End If %>  
			}
			
        function OnChangePalletCBM()
            {
                document.Form1.txtPalletCBM.value = getNumeric(document.Form1.txtPalletCBM.value);
                if(getNumeric(document.Form1.txtPalletCBM.value) <= 0) CalcPalletCBM();
            }
        function CalcPalletCBM()
			{
			    var jDimn = '', jCBM = 0;    

			    if(document.Form1.hdOpDimnUnit == null || document.Form1.txtPalletDimn0 == null || document.Form1.txtPalletDimn1 == null || document.Form1.txtPalletDimn2 == null) return;
			    
			    document.Form1.txtPalletDimn0.value = getNumeric(document.Form1.txtPalletDimn0.value);
			    document.Form1.txtPalletDimn1.value = getNumeric(document.Form1.txtPalletDimn1.value);
			    document.Form1.txtPalletDimn2.value = getNumeric(document.Form1.txtPalletDimn2.value);

			    jCBM = getNumeric(document.Form1.txtPalletDimn0.value) * getNumeric(document.Form1.txtPalletDimn1.value) * getNumeric(document.Form1.txtPalletDimn2.value);
                if(getInteger(document.Form1.hdOpDimnUnit.value) == 0) jCBM = jCBM * (2.54*2.54*2.54)
                jCBM = jCBM / (100*100*100);
                
                document.Form1.txtPalletCBM.value = roundfloat(jCBM,4);
                document.Form1.txtPalletDimn.value = getInteger(document.Form1.hdOpDimnUnit.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn0.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn1.value)
                    +'x'+ getNumeric(document.Form1.txtPalletDimn2.value);
			}
			
		function SetOPDimnUnit(jValue)
			{
                if(document.Form1.rdOPDimn == null || document.Form1.rdOPDimn.length == null) return;
                document.Form1.rdOPDimn[jValue].checked = true;
                document.Form1.hdOpDimnUnit.value = jValue;
                CalcSmplCBM();
                CalcItemCBM();
                CalcInnerPackCBM();
                CalcMasterPackCBM();
                CalcPalletCBM();
			}
			
		function SetOpWtRadio(jValue)
			{
                if(document.Form1.rdOPWt == null || document.Form1.rdOPWt.length == null) return;
                document.Form1.rdOPWt[jValue].checked = true;
                document.Form1.hdOpWtDescr.value = jValue;
                document.Form1.hdWeightUnit.value = jValue;
			}
		
		function SetSampleWtRadio(jValue)
		    {
                if(document.Form1.rdWT == null || document.Form1.rdWT.length == null) return;
                document.Form1.rdWT[jValue].checked = true;
                document.Form1.hdWeightUnit.value = jValue;
            }
            
        // ====== End Validate Dates =================================================

        // ====== Call Master & Helps ================================================
		 function PBaseHelp()
            {
                if(IsBlank(document.Form1.txtPBMat2.value)) return;

                document.Form1.hdPBMat.value = document.Form1.txtPBMat2.value;
                document.Form1.txtPBMat2.value = "";

                var ItemID = document.Form1.hdPBMatID.value;
			    var arrItem = ItemID.split("|");
			    document.Form1.hdPBMatID.value =  arrItem[0];
			    if(arrItem.length > 1) document.Form1.hdTnaTemp.value =  arrItem[1];
            }
		 function SBaseHelp()
            {
                if(IsBlank(document.Form1.txtSBMat2.value)) return;

                document.Form1.hdSBMat.value = document.Form1.txtSBMat2.value;
                document.Form1.txtSBMat2.value = "";

                var ItemID = document.Form1.hdSBMatID.value;
			    var arrItem = ItemID.split("|");
			    document.Form1.hdSBMatID.value =  arrItem[0];
            }

            function OpenMaterialHelp1(txtID, txtText, sItemTypeID, sItemCatgID) {
            var sURL, sParam, sSearchOn;
            if(sItemTypeID==undefined){
             sItemTypeID = '';
            }
            sItemCatgID = '';
           
            sParam = "OptionID=301068000&IdField="+txtID+"&TextField="+txtText+"&ItemTypeID="+sItemTypeID+"&ItemCatgID="+sItemCatgID+"&intmode=2&NAVMode=6";
            OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
            }

            function OpenMaterialHelp(txtID, txtText) {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/helps/MaterialHelpList.aspx?IdField="+txtID+"&TextField="+txtText+"&CatgID=02&CallingRef=<%=strOptionID%>|<%=strpRowID%>")
            }
		 
        function BaseMaterial_OnHelpSelected() {
            var sID, sDs, aVal, IsChanged;

            sDs = GetValueByID('hdBMat2');
            sID = GetValueByID('hdPBMatID');
            //SetValueByID('hdPBMatID', '', ''); 
            SetValueByID('hdBMat2', '', '');
            if (IsBlank(sDs)) return;

            document.Form1.hdPBMat.value = document.Form1.hdBMat2.value;

            aVal = sID.split('|');
            if (aVal.length < 2) return;

	        IsChanged = allTrim(GetValueByID('hdBMatID')) != allTrim(aVal[0]);

            SetValueByID('hdPBMat', '', sDs);
            SetValueByID('hdPBMatID', '', allTrim(aVal[0]));
            SetValueByID('hdTnaTemp', '', allTrim(aVal[1]));
			    
	        if(!IsChanged) return;

            <% If Trim(strpRowID) = "" Or Not blnViewCostsheet Then Response.Write("return;" & vbNewLine)  %>

            SampleCostsheetMaterial_UpdateSampleCostsheetMaterial();

            <% If intPackCalculation > 0 Then %>
                    jsChangePackType();
            <% End If %>
        }
         function OpenHelp(jHelpID, TxtText, txtID)
		    {
    		  window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&SearchOn=","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
        function CallAsso(jGenID, jRowID, jType, hdObj)
            {
                switch (jGenID)
                    {
                        case 'ASSONAV': 
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionID=301052000&AssociateTypeID="+jType+"&AssoType="+jType+"&AssoID=&Mode=&Param=1","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
                            break;
                       case 'ASSOENTRY': 
                            if(IsBlank(jRowID) && hdObj != null) jRowID = hdObj.value;
                            if(IsBlank(jRowID)) return;
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionID=301052000&AssociateTypeID="+jType+"&AssoType="+jType+"&AssoID="+jRowID+"&Mode=1&Param=1","_blank","toolbar=no, status=yes, scrollbars");
                            break;
                    }
            } 
        //==================Show Tree  =============================

         function ShowCSTree(jCSID, jCSType, jCSReverse) {
            ShowTree(jCSID, jCSReverse);
           
            objEx =  GetObjectByID('ex' +jCSID);
            if(objEx == null ) return;
            
            var jCSShow = GetDisplayStyle(objEx);
            objEx = GetObjectByID('ancCaption' +jCSID);
            if(objEx != null ) objEx.style.fontWeight = (jCSShow ? 'bold' : 'normal');

            objEx = GetObjectByID('txtCSCost' +jCSType);
            if(objEx != null ) objEx.style.fontWeight = (jCSShow ? 'bold' : 'normal');
            
        }

	function Close()
		{
			window.close(); 
		}
      function CalculateOverage() {
            var Overage=0,OveragePer=0,Qty=0;

            Qty= getNumeric(GetObjectByID('txtQty').value);
            OveragePer =  getNumeric(GetObjectByID('txtOveragePer').value);
           
//            if(OveragePer == null ||  OveragePer == 0 || Qty==null || Qty==0)
//            {
//             GetObjectByID('txtOverageValue').value=GetObjectByID('txtQty').value;
//             GetObjectByID('txtOveragePer').value=0;
//            // return;
//            }
             if(getNumeric(OveragePer)!=0 ){
            
              Overage=getNumeric(Qty)+getNumeric((getNumeric(Qty)*getNumeric(OveragePer)/100));
          
              }
              else
              {
              Overage=(getNumeric(Qty));
              }
              GetObjectByID('txtOverageValue').value=roundfloat(Overage);
              GetObjectByID('hdOverageValue').value=roundfloat(Overage);
              SetValueByID('hdOveragePer','',OveragePer);
             // CalculateCost();

              AllTable_Mat_Calculation();
        }  

      //Added by Amit Tiwari On 20-Nov-2014 For Print MRP Option  
       function PrintDocs(jrptType,jRowID,jModule,jMode) {
	    if(jMode > 0)
        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&module="+jModule+"&rptType="+jrptType+"");
	    else
    	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jrptType+"");
	    }

         //Added by Deepak
        function AfterMRPGenrate(OptionID,POItemRowID, POMRPHdrID) {
      
if(<%=Iif(blnRefresh,1,0)%>==1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnRefresh != null) 
				    window.opener.document.Form1.btnRefresh.click();
parent.location = 'MRPTranx.aspx?OptionID='+ OptionID+'&Mode=1&POItemRowID='+POItemRowID+'&POMRPHdrID='+POMRPHdrID+'';
 return;
}
	
        </script>

    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <%
        Dim intRowspan As Integer
        Response.Write("<table cellSpacing='0' cellPadding='0'  width='100%' border='0'>")

        If intParentID = 0 Then
            'Apply Header Footer 23June2015(By DK)
            FrontObject.GetPageHeader("MRPTranx", False, False, IIf(blnShowImage, "9", "5"), 1, "&nbsp;" & IIf(Trim(strContextString) = "", "Material Resource Planing", Trim(strContextString)) & "", "<input type='button' id='btnClose1' name='btnClose1' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")
			
            'Response.Write("<tr class='GroupHead' height='20'>")
            'Response.Write("<td colspan='" & IIf(blnShowImage, "9", "5") & "'>&nbsp;" & IIf(Trim(strContextString) = "", "Material Resource Planing", Trim(strContextString)) & "</td>")
            'Response.Write("<td align='right'>")
            'Response.Write("<INPUT id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' name='btnClose'>&nbsp;")
            'Response.Write("</td>")
            'Response.Write("</tr>")
        End If
    %>
    <!--==================================Button Header=============================================================-->
    <tr height='26'>
        <td align="right" colspan="2" valign="top" class="BorderLeft BorderBottom">
            &nbsp;
               <% If lblErrorMsg.Visible Then%>
    <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:Label>
    <% End If%>

            <input type="submit" name="btnSave" id="btnSave" value="Save " runat="server" class="InputButtonBorder XXSmall"
                onclick="return MRPCostSheet_Save()" style="width: 60px; height: 20px; visibility: hidden"
                tabindex='192' />
            <input type="submit" name="btnUpdate" id="btnUpdate" value="Update" runat="server"
                class="InputButtonBorder XXSmall" onclick="return MRPCostSheet_Save()" style="width: 60px;
                height: 20px; visibility: hidden" tabindex='192' />
            <input type="submit" id="btnHold" name="btnHold" value="Hold..." runat="server" class="InputButtonBorder XXSmall"
                style="width: 60px; height: 20px; visibility: hidden" />
            <input type="button" id="btnCancel" name="btnCancel" value="Cancel..." runat="server"
                class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
            <input type="submit" id="btnClose" name="btnClose" value="Close..." runat="server"
                class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
            <input type="submit" id="btnDelete" name="btnDelete" value="Delete..." runat="server"
                class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
            <input type="submit" id="btnRework" name="btnRework" value="Rework" runat="server"
                class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
            <input type="submit" id="btnVerify" name="btnVerify" value="Verify..." runat="server"
                class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
            <input type="submit" id="btnApprove" name="btnApprove" value="Approve..." runat="server"
                class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
            <input type="submit" id="btnOrderTracking" name="btnOrderTracking" value="General Order Tracking" runat="server"
                class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
        </td>
        <td nowrap colspan='4' align='right' class="BorderBottom BorderRight">
          <div style=" text-align:right; width:auto; display: inline-block;">
            <cc1:C1Menu ID="mnuPOOptions" runat="server" WindowCollisionDetection="true" ExpandDelay="500"
                CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" ExpandAnimation="UnFold"
                VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" />
          </div>
        </td>
    </tr>
    <!--==================================Button Header=============================================================-->
    <%
        If (dtContextInfo.Rows.Count < 1) Then
            Return
        End If
        ' -- Customer, Buyer PO No. & Date --------------------------------------------
        Response.Write("<tr height='22'>")
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
        Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
        If blnShowCustomer Then
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CustomerName") & "</a>")
        Else
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CompanyName") & "</a>")
        End If
        Response.Write("&nbsp;</td>")

        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " No.&nbsp;</td>")
        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
        Response.Write("" & dtContextInfo.Rows(0).Item("BuyerPONo") & "")
        Response.Write("&nbsp;</td>")

        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " Date&nbsp;</td>")
        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
        Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("BuyerPODt")) & "")
        Response.Write("&nbsp;</td>")
			    
        If blnShowImage Then
            intRowspan = 4
            If dtContextInfo.Rows(0).Item("ItemID") <> Trim(dtContextInfo.Rows(0).Item("SetItemID")) Then intRowspan += 1
            If Trim(dtContextInfo.Rows(0).Item("TnAID")) <> "" Then intRowspan += 1
			        
            Response.Write("<td rowspan='" & intRowspan & "' colspan='4' width='25%' align='center' valign='center' class='BorderRight'>")

            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
          & "Images\" & Trim(dtContextInfo.Rows(0).Item("ImageName"))
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                   "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                   "&Width=180&Height=150"
            Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' onclick='window.open(" & Chr(34) & strImageFileName & Chr(34) & ")' style='cursor:pointer'>")
        Else : Response.Write("&nbsp;")
        End If
        Response.Write("</td>")
			    
        Response.Write("</tr>")
        ' -----------------------------------------------------------------------------

        ' -- Vendor, PO No. & Receipt Date --------------------------------------------
        Response.Write("<tr height='22'>")
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
        Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
        If blnShowVendor Then
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("VendorName") & "</a>")
        Else
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CompanyName") & "</a>")
        End If
        Response.Write("&nbsp;</td>")

        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & "&nbsp;</td>")
        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & ")' class='AncHomePage'>" & Trim(dtContextInfo.Rows(0).Item("IIPONo")) & "</a>")
        If dtContextInfo.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf((Not IsPOApprovalEnabled And dtContextInfo.Rows(0).Item("POStatus") > 0) Or (IsPOApprovalEnabled And dtContextInfo.Rows(0).Item("POStatus") < 70), " /", "") & "</sup></span>")
        Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("POStatus") = 65, "Closed", IIf(dtContextInfo.Rows(0).Item("POStatus") = 50, "Cancel", IIf(dtContextInfo.Rows(0).Item("POStatus") = 70, "Approved", IIf(dtContextInfo.Rows(0).Item("POStatus") = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending", ""))))) & "</sup></span>")
        Response.Write("&nbsp;</td>")

        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "&nbsp;</td>")
        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
        Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ReciptDate")) & "")
        Response.Write("&nbsp;</td>")
			    
        Response.Write("</tr>")
        ' -----------------------------------------------------------------------------

        ' -- Set Description & Set Qty ------------------------------------------------
        If dtContextInfo.Rows(0).Item("ItemID") <> Trim(dtContextInfo.Rows(0).Item("SetItemID")) Then
            Response.Write("<tr height='22'>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Set Description&nbsp;</td>")
            Response.Write("<td width='78%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            If Trim(dtContextInfo.Rows(0).Item("SetItemID")) <> "" Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("SetItemID") & Chr(34) & ")' class='questions'>")
            If Trim(dtContextInfo.Rows(0).Item("SetItemID")) = "" Then
                Response.Write(dtContextInfo.Rows(0).Item("ItemSet"))
            Else
                Response.Write(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("SetItemNo"), 2))
            End If
            If Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) <> "" Then Response.Write(" (" & Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) & ")")
            Response.Write("</a>&nbsp;</td>")
			            
            Response.Write("<td width='2%' nowrap align='left' valign='Top' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>Quantity</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='right' valign='Top' class='BorderRight BorderBottom questext2'>")
            Response.Write("" & Format(dtContextInfo.Rows(0).Item("SetQty"), "##,##0") & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
        End If

        ' -----------------------------------------------------------------------------

        ' -- Item Ref - Customer, Vendor, & UPC ---------------------------------------
        Response.Write("<tr height='22'>")
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")), Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32"))) & "</a>")
        Response.Write("&nbsp;<img style='CURSOR: pointer' alt='Set Item Visibility' " _
                    & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtContextInfo.Rows(0).Item("HotStatus"))) & "' " _
                    & " " & IIf(intMode > 0, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtContextInfo.Rows(0).Item("ItemHdrRowID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
                    & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
        Response.Write("&nbsp;</td>")
        Response.Write("<td nowrap align='left' valign='middle' " & IIf(InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1, "width='38%'", "width='68%' colspan='3'") & " class='BorderRight BorderBottom questext2'>")
        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, dtContextInfo.Rows(0).Item("VendorItemRef"), dtContextInfo.Rows(0).Item("CustomerItemRef")) & "</a>")
        Response.Write("&nbsp;</td>")

        If InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0 Then
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Customer Order Ref.&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")

            If Trim(dtContextInfo.Rows(0).Item("SOItemDtlID")) <> "" Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("SOID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("SOItemHdrID") & Chr(34) & ")' class='questions'>")
                Response.Write(IIf(Trim(dtContextInfo.Rows(0).Item("SOBuyerPONo")) <> "", Trim(dtContextInfo.Rows(0).Item("SOBuyerPONo")), Trim(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("SOID"), 3))))
                If Not IsDBNull(dtContextInfo.Rows(0).Item("SODeliveryDate")) Then
                    Response.Write(" Deliver by: " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("SODeliveryDate")))
                ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("SOReciptDate")) Then
                    Response.Write(" Received on: " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("SOReciptDate")))
                End If
                Response.Write("</a>")
            End If
            Response.Write("&nbsp;</td>")
        ElseIf InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1 Then
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("VendorItemRef") & "</a>")
            Response.Write("&nbsp;</td>")
        End If
                
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>BarCode</a>")
        Response.Write("&nbsp;</td>")
        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("UPCNo") & "</a>")
        Response.Write("&nbsp;</td>")
        Response.Write("</tr>")
        ' -----------------------------------------------------------------------------

        ' -- Item Description & Qty ---------------------------------------------------
        Response.Write("<tr height='22'>")
        Response.Write("<td width='2%' nowrap align='left' valign='Top' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Item Description&nbsp;</td>")
        Response.Write("<td width='38%' align='left' valign='Top' class='BorderRight BorderBottom questext2'>")
        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("ItemDescr") & "</a>")
        Response.Write("&nbsp;</td>")
		        
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Code&nbsp;</td>")
        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='AncHomePage'>")
        Response.Write(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2))
        If Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) <> "" Then Response.Write(" (" & Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) & ")")
        Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("POItemStatus") = 65, "Closed", IIf(dtContextInfo.Rows(0).Item("POItemStatus") = 50, "Cancel", IIf(dtContextInfo.Rows(0).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup></span>")
        Response.Write("</a>&nbsp;</td>")

        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
        'Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>Item Qty</a>")
        Response.Write("MRP Date")
        Response.Write("&nbsp;</td>")
        Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
        If intMode = 1 Then Response.Write(" " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("MRPDate")) & " ")
        ' Response.Write("" & Format(dtContextInfo.Rows(0).Item("SetQty") * dtContextInfo.Rows(0).Item("QtySet"), "##,##0") & "")
        Response.Write("&nbsp;</td>")
        Response.Write("</tr>")
        Response.Write("<tr height='22'><td rowspan='3' width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Qty Detail&nbsp;</td>")
        Response.Write("<td rowspan='3' width='2%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>")
       
        Response.Write("<table cellspacing='0' cellpadding='0' border='0' width='100%'>")
        Response.Write("<tr height='24px'><td class='BorderBottom questext2'></td><td  width='2%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>PO Item Qty&nbsp;</td>")
        Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;<input type='hidden' name='hdPOItemUnit' id='hdPOItemUnit' value='" & Trim(dtContextInfo.Rows(0).Item("POItemUnit")) & "' /><input type='text' Readonly='True' name='txtPOItemQty' id='txtPOItemQty' onblur='checkNumeric(this,0)' value='" & Val(dtContextInfo.Rows(0).Item("POItemQty")) & "' maxlength='10' class='questext2 InputNoBorder' style='width:60px; background-color: transparent; text-align: right'>&nbsp;</td>")
        Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderBottom questext2'>&nbsp;" & Trim(dtContextInfo.Rows(0).Item("POItemUnitDS")) & "&nbsp;</td>")
        Response.Write("</tr>")
        Response.Write("<tr height='24px'><td class='BorderBottom questext2' align='right'><img style='cursor: pointer;" & IIf(Val(dtContextInfo.Rows(0).Item("UnitConversionExit")) < 1, "visibility:hidden;", "") & "' onclick=javascript:jsCallMasterForm('UNIT_CONVER','301095000','50') alt='Add Unit Conversion' Title='Add Unit Conversion'  src='../sysImages/question.gif' name='UCImg' id='UCImg'  /><input type='hidden' name='hdUnitConversionExit' id='hdUnitConversionExit' value='" & Val(dtContextInfo.Rows(0).Item("UnitConversionExit")) & "' />&nbsp;</td><td  nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>MRP Item Qty&nbsp;</td>")
        Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>")
        Response.Write("<input type='text' Readonly='True' name='txtQty' id='txtQty' onblur='checkNumeric(this,0)' value='" & Val(dtContextInfo.Rows(0).Item("ItemQty")) & "' maxlength='10' class='questext2 InputNoBorder' style='width:70px; background-color: transparent; text-align: right'>")
        Response.Write("&nbsp;</td>")
        Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderBottom questext2'>&nbsp;<input type='hidden' name='hdItemUnit' id='hdItemUnit' value='" & Trim(dtContextInfo.Rows(0).Item("ItemUnit")) & "' />")
        Response.Write(FrontObject.FillHTMLComboGenDef("cboUnit", "050", Trim(dtContextInfo.Rows(0).Item("ItemUnit")), Val(iMRPStatus) = 0, "UnitConversionChanged()", "", "", "", "", "70px", strClass:="InputBorder questext2 XXSmall"))
        Response.Write("&nbsp;</td>")
        Response.Write("</tr>")
        Response.Write("<tr height='24px'><td class='questext2'></td><td  nowrap align='right' valign='middle' class='BorderRight questext2'>Overage Qty&nbsp;</td>")
        Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderRight questext2'>&nbsp;")
        Response.Write("<input type='text' name='txtOveragePer' id='txtOveragePer' onblur='checkNumeric(this,0)' value='" & IIf(Val(dtContextInfo.Rows(0).Item("OveragePer")) > 0, Format(dtContextInfo.Rows(0).Item("OveragePer"), "0.00"), "0") & "' maxlength='10' class='InputBorder questext2' style='width:50px; background-color: transparent; text-align: right' onChange='CalculateOverage();'>%&nbsp;&nbsp;")
        Response.Write("<input type='hidden' name='hdOveragePer' id='hdOveragePer' value='" & IIf(Val(dtContextInfo.Rows(0).Item("OveragePer")) > 0, Format(dtContextInfo.Rows(0).Item("OveragePer"), "0.00"), "0") & "' />")
        Response.Write("</td>")
        Response.Write("<td width='2%' nowrap align='right' valign='middle' class='questext2'>&nbsp;")
        
        Response.Write("<input type='text' name='txtOverageValue' readonly id='txtOverageValue' onblur='checkNumeric(this,0)' value='" & Val(dtContextInfo.Rows(0).Item("OverageQty")) & "' maxlength='10' class='InputNoBorder questext2' style='width:70px; background-color: transparent; text-align: right' onchange='CalculateCost();'>&nbsp;")
        Response.Write("<input type='hidden' name='hdOverageValue' id='hdOverageValue' value='" & Val(dtContextInfo.Rows(0).Item("OverageQty")) & "' />")
        
        Response.Write("</td>")
        Response.Write("</tr>")
        Response.Write("</table></td>")
        
        
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(intMode = 1, "Total Cost", "") & "&nbsp;</td>")
        
        Response.Write("<td colspan='1' width='30%' class='BorderRight BorderBottom questext2'>")
        If intMode = 1 Then
             Response.Write("<input type='text' name='txtTotalMRPCost' id='txtTotalMRPCost' value=''  class='InputNoBorder questext2' readonly />")
        End If
        Response.Write("</td>")
        
        
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(intMode = 1, "MRP Status", "") & "&nbsp;</td>")
        Response.Write("<td colspan='1' width='30%' class='BorderRight BorderBottom questext2'>")
        If intMode = 1 Then
            Dim strValue As String
            strValue = FrontObject.MRPStatus(Val(dtContextInfo.Rows(0).Item("MRPStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, True)
          
            Response.Write("&nbsp;<span class='Bold'>" & (strPoMRPHdrID) & "</span>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & strValue & "</sup></span>")

            Response.Write("<br />&nbsp;<span class=NinePX'>-&nbsp;created on:&nbsp;" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("MRPDate")) & "</span>")
        End If
        Response.Write("</td>")
        
        Response.Write("</tr>")
        
        Response.Write("<tr>")
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight questext2'>&nbsp;&nbsp;</td>")
        Response.Write("</td>")
        Response.Write("<td colspan='1' width='30%' class='BorderRight questext2'>")
        Response.Write("</td>")
        
        
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight questext2'>&nbsp;&nbsp;</td>")
        Response.Write("<td colspan='1' width='30%' class='BorderRight questext2'>")
        Response.Write("</td>")
        Response.Write("</tr>")
        
        Response.Write("<tr>")
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;&nbsp;</td>")
        Response.Write("</td>")
        Response.Write("<td colspan='1' width='30%' class='BorderRight BorderBottom questext2'>")
        Response.Write("</td>")
        
        
        Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;&nbsp;</td>")
        Response.Write("<td colspan='1' width='30%' class='BorderRight BorderBottom questext2'>")
        Response.Write("</td>")
        Response.Write("</tr>")
        
        'Response.Write("<tr height='22'><td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
        'Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='questions'>Item Qty</a>")
        'Response.Write("&nbsp;</td>")
        'Response.Write("<td width='38%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>")
        'Response.Write("<input type='hidden' name='hdPOItemUnit' id='hdPOItemUnit' value='" & Trim(dtContextInfo.Rows(0).Item("POItemUnit")) & "' />")
        ''Response.Write("<input type='text' Readonly='True' name='txtPOItemQty' id='txtPOItemQty' onblur='checkNumeric(this,0)' value='" & Val(dtContextInfo.Rows(0).Item("POItemQty")) & "' maxlength='10' class='questext2 InputBorder' style='width:60px; background-color: transparent; text-align: right'>")
        'Response.Write(Trim(dtContextInfo.Rows(0).Item("POItemUnitDS")))
        'Response.Write(FrontObject.FillHTMLComboGenDef("cboUnit", "050", Trim(dtContextInfo.Rows(0).Item("ItemUnit")),True , "UnitConversionChanged()", "", "", "", "", "70px", strClass:="InputBorder questext2 XXSmall"))
        'Response.Write("<input type='text' Readonly='True' name='txtQty' id='txtQty' onblur='checkNumeric(this,0)' value='" & Format(dtContextInfo.Rows(0).Item("SetQty") * dtContextInfo.Rows(0).Item("QtySet"), "0.00") & "' maxlength='10' class='questext2 InputBorder' style='width:70px; background-color: transparent; text-align: right'>")
        'Response.Write("&nbsp;</td>")
        'Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Overage Qty&nbsp;</td>")
        'Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
        'Response.Write("<input type='text' name='txtOveragePer' id='txtOveragePer' onblur='checkNumeric(this,0)' value='" & IIf(Val(dtContextInfo.Rows(0).Item("OveragePer")) > 0, Format(dtContextInfo.Rows(0).Item("OveragePer"), "0.00"), "0") & "' maxlength='10' class='InputBorder questext2' style='width:50px; background-color: transparent; text-align: right' onChange='CalculateOverage();'>%&nbsp;&nbsp;")
        'Response.Write("<input type='hidden' name='hdOveragePer' id='hdOveragePer' value='" & IIf(Val(dtContextInfo.Rows(0).Item("OveragePer")) > 0, Format(dtContextInfo.Rows(0).Item("OveragePer"), "0.00"), "0") & "' />")
        'Response.Write("<input type='text' name='txtOverageValue' readonly id='txtOverageValue' onblur='checkNumeric(this,0)' value='" & IIf(Val(dtContextInfo.Rows(0).Item("OverageQty")) > 0, Format(dtContextInfo.Rows(0).Item("OverageQty"), "0.00"), Format(dtContextInfo.Rows(0).Item("SetQty") * dtContextInfo.Rows(0).Item("QtySet"), "0.00")) & "' maxlength='10' class='InputBorder questext2' style='width:70px; background-color: transparent; text-align: right' onchange='CalculateCost();'>")
        'Response.Write("<input type='hidden' name='hdOverageValue' id='hdOverageValue' value='" & IIf(Val(dtContextInfo.Rows(0).Item("OverageQty")) > 0, Format(dtContextInfo.Rows(0).Item("OverageQty"), "0.00"), Format(dtContextInfo.Rows(0).Item("SetQty") * dtContextInfo.Rows(0).Item("QtySet"), "0.00")) & "' />")
        'Response.Write("&nbsp;</td>")
        'Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;MRP Status&nbsp;</td>")
        'Response.Write("<td colspan='1' width='30%' class='BorderRight BorderBottom questext2'>")
        'If intMode = 1 Then
        '    Dim strValue As String
        '    strValue = FrontObject.MRPStatus(Val(dtContextInfo.Rows(0).Item("MRPStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, True)
          
        '    Response.Write("&nbsp;<span class='Bold'>" & (strPoMRPHdrID) & "</span>")
        '    Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & strValue & "</sup></span>")

        '    Response.Write("<br />&nbsp;<span class=NinePX'>-&nbsp;created on:&nbsp;" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("MRPDate")) & "</span>")
        'End If
        'Response.Write("</td></tr>")
        
        
        
        'If intMode = 1 Then
        '    Response.Write("<tr height='22'>")
        '    Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Total Cost&nbsp;</td>")
        '    Response.Write("<td colspan='1' width='30%' class='BorderRight BorderBottom questext2'>")
        '    Response.Write("<input type='text' name='txtTotalMRPCost' id='txtTotalMRPCost' value=''  class='InputBorder questext2' readonly />")
        '    Response.Write("</td>")
        '    Response.Write("</tr>")
        'End If
        
        Response.Write("<tr ><td colspan='6' class='FourPX'>&nbsp;</td></tr>")
        Response.Write("</table>")
		     
        DisplayIntimationDtl()
        
        'DisplayMRPCostSheet_MultipleMaterial()
        %>
            <!--===== TabList Div =====================================================================================-->
	<div style="padding:0 4px 0 4px;">
    <table border="0" cellpadding="0" cellspacing="0" width="100%" >
        <tr>
         <td class="tablistWrapper" >
            <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                <ul id="tabUL1">
                    <li><a id = "exHdrMaterial_a" onclick="MakeMeSelected(this.id,'exHdrMaterial')"; ><strong>Material</strong></a></li>
                    <li><a id = "exHdrProduction_a" onclick="MakeMeSelected(this.id,'exHdrProduction')"; ><strong>Production</strong></a></li>
                    <li><a id = "exHdrOverHead_a" onclick="MakeMeSelected(this.id,'exHdrOverHead')"; ><strong>OverHead</strong></a></li> 
                    <li><a id = "exHdrProfitability_a" onclick="MakeMeSelected(this.id,'exHdrProfitability')"; ><strong>Profitability</strong></a></li>                             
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
    <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>" >
        <%
            DisplayMRPCostSheet()
        
            If ProfitabiltyHide Then
                DisplayProfitability()
            End If
        %>

    <!--===== TabList Container Div Close =============================================================-->
    </div>
    <!--===============================================================================================--> 

        <%  
            '---------- Write for Add New Material in Costsheet ----------			   
            Response.Write("<input type='hidden' name='hdMRPCostSheet_AddRowID' id='hdMRPCostSheet_AddRowID' />")
        Response.Write("<input type='hidden' name='hdSetSampleIDs' id='hdSetSampleIDs' />")
        Response.Write("<input type='text' name='hdSetSample' id='hdSetSample'  style='height:0px; width:0px;' onfocus='CallSampleDtlForm(2)' />")
            Response.Write("<input type='text' name='hdMRPCostSheet_AddRowDs' id='hdMRPCostSheet_AddRowDs' onfocus='Material_HelpSelected()' style='height:0px; width:0px;' />")
        Response.Write("<input type='button' name='btnPOHelp' id='btnPOHelp' onclick='CallSampleDtlForm(3)' style='height:0px; width:0px;' />")
        Response.Write("<input type='hidden' name='hdCopyMRPFrom' id='hdCopyMRPFrom' />")
            '-----------Write for Add New Material Process ---------------			   
            Response.Write("<input type='hidden' name='hdMaterialProcess_AddRowDs' id='hdMaterialProcess_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdMaterialProcess_AddRowID' id='hdMaterialProcess_AddRowID' />")
            Response.Write("<input type='hidden' name='hdMaterialProcess_Save' id='hdMaterialProcess_Save' />")
			    
            '----------------------------Added by Vinay Rai For Input Material-----------------------------------
            Response.Write("<input type='hidden' name='hdInputMaterial_AddRowDs' id='hdInputMaterial_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdInputMaterial_AddRowID' id='hdInputMaterial_AddRowID' />")
            Response.Write("<input type='hidden' name='hdInputMaterial_Save' id='hdInputMaterial_Save' />")
			    
            '----------------------------Added by Vinay Rai For OutPut Material-----------------------------------
            Response.Write("<input type='hidden' name='hdOutPutMaterial_AddRowDs' id='hdOutPutMaterial_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdOutPutMaterial_AddRowID' id='hdOutPutMaterial_AddRowID' />")
            Response.Write("<input type='hidden' name='hdOutPutMaterial_Save' id='hdOutPutMaterial_Save' />")
            
            Response.Write("<input type='hidden' id='hdPOMRPHdrID' name='hdPOMRPHdrID' value='" & Trim(strPoMRPHdrID) & "' />")
            Response.Write("<input type='hidden' name='hdOldInputMaterialIDs' id='hdOldInputMaterialIDs' />")
            Response.Write("<input type='hidden' name='hdOldInputMaterialDsc' id='hdOldInputMaterialDsc' />")
            Response.Write("<input type='hidden' name='hdNewInputMaterialIDs' id='hdNewInputMaterialIDs' />")
            Response.Write("<input type='hidden' name='hdNewInputMaterialDsc' id='hdNewInputMaterialDsc' />")
            Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>")
    %>
 
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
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
        <ContentTemplate>
        <!------------Generate Supplier PO---By Deepak 29 Nov 2014---------->
        <table width="100%"  cellspacing='0' cellpadding='1'  border='0'>
        <tr><td align="center"  class='GroupHead' height='25px'>
        <a style="cursor:pointer; text-decoration:UNDERLINE;" onclick='GenerateOrder()' title='Generate Supplier Order' >Generate Order</a>
        </td>
        </tr>
        <tr><td align="center" >
           <table name='Generate_VPO' id='Generate_VPO' width="100%"  cellspacing='0' cellpadding='1'  border='0'>
          </table>
         <br />
         </td></tr>
        </table>
        <!------------Generate Supplier PO---By Deepak 29 Nov 2014---------->
        </ContentTemplate>
       
    </cw1:C1Window>
    <%
        'Apply Header Footer 23June2015(By DK)
        FrontObject.GetPageFooter("MRPTranx", False, True, 1, 1, "<div class='XXSmall Italic'></div>", "<div class='XXSmall Italic'><font></font></div>")
        
        %>
    <!------------Generate Supplier PO---By Deepak 29 Nov 2014---------->
    <%--<div class='Popup_MainDiv' id="Div_VPO" name="Div_VPO" style="display:none;">
    <div  class='Popup_SubDiv' id="Div_CenterDiv" name="Div_CenterDiv">
     <img src='../sysImages/close.png' class='Popup_close' onclick ="CloseVPO()" />
     <div width="100%"  class="GroupHead Popup_Heading">Generate Supplier PO</div>
        
    </div>
    </div>--%>
    <!------------Generate Supplier PO---By Deepak 29 Nov 2014---------->

     <!-- --------------C1 Window--------------------------------------------------- -->
   <cw1:C1Window ID="C1Window1" runat="server" StartPosition="Manual" AllowMove="True"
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
         <div id ="dvHeaderMsg" name="dvHeaderMsg"></div>
           <table id="MRPVerificationIntimationTbl" name = "MRPVerificationIntimationTbl" width="100%" cellspacing='0' cellpadding='1'  border='0'>           
          </table>
          <div style="text-align:right; margin-top:4px;">
          <div id ="dvSuccessMsg" name="dvSuccessMsg" style="font-weight:bold;"></div>
          <input type='button' id='btnSendIntimationNow' name='btnSendIntimationNow' onclick="javascript:SendMRPVerificationEmail()" value="Send Mail" style='width:100px; height: 24px; margin-left: 4px; float:right ; visibility:hidden;' class='InputButtonBorder XXSmall' />
          <input type='hidden' id='hdMRPVirificationEmailList_Save' name='hdMRPVirificationEmailList_Save' value="" />
          </div>          
        </ContentTemplate>
    </cw1:C1Window>
    

    </form>
</body>
</html>
