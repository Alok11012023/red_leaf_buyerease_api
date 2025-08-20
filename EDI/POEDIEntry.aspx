<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POEDIEntry" CodeFile="POEDIEntry.aspx.vb"  validateRequest="false" EnableEventValidation="false" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPoedientry" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
<script type="text/javascript" language="javascript">
	function toggleTable(iRowID) {
    var lTable = document.getElementById("TBL_BREAKUP"+iRowID);
      var TD = document.getElementById("TDQTY_"+iRowID);
    if(lTable.style.display == "block")
    {
    lTable.style.display= "none";
   TD.className ="BorderRight BorderTopSilver XXSmall";
    }
    else
    {
    lTable.style.display= "block";
    TD.className ="BorderRight BorderTopSilver XXSmall";
     TD.className ="BorderRight BorderTopSilver XXSmall silver";
    }
    //lTable.style.display = (lTable.style.display == "block") ? "none" : "block";
 
}

		//========================= Save Validations ======================================
        function callSubmit(jMode)
            {
                if(!SaveItemDetails(jMode)) return false;
                
                if(document.Form1.cboMR != null) document.Form1.cboMR.disabled = false;
                if(document.Form1.cboTeam != null) document.Form1.cboTeam.disabled = false;
                if(document.Form1.cboQR != null) document.Form1.cboQR.disabled = false;
                if(document.Form1.cboLR != null) document.Form1.cboLR.disabled = false;
                if(document.Form1.cboQPA != null) document.Form1.cboQPA.disabled = false;

                if(document.Form1.cboVendorContact != null) document.Form1.cboVendorContact.disabled = false;
                if(document.Form1.cboShipmentTerms != null) document.Form1.cboShipmentTerms.disabled = false;

                return true;            
            }
	function SaveItemDetails(jAction)
		{
			var i, jFldSep='!~|', jItemDtlStr='';

			if(document.Form1.hdItemID == null) return true;
			
			if(document.Form1.hdItemID.length == null)
				{
                    objUserAction = eval('document.Form1.hdAction' + 0);
                    objStatus = eval('document.Form1.hdStatus' + 0);

				    if(jAction>0 && objStatus.value != 50 && allTrim(objUserAction.value) != 'SKIP')
				        {
		                    if(getNumeric(document.Form1.hdColorID.value) > 0 && IsBlank(document.Form1.hdColorID.value) )
		                        {
                                    alert("Please specify Color!")
                                    document.Form1.txtCustomerItemRef.focus();
                                    return false;    
		                        }
		                    if(getNumeric(document.Form1.txtQty.value) <= 0)
		                        {

                                <% if Trim(dtEDIHdr.Rows(0)("EDIProfileID")) <> "DEL0000001" Then %>
                                    alert("Please specify Order Quantity!")
                                    document.Form1.txtQty.focus();
                                    return false;
                                <%End If %>
		                        }

		                    if(IsBlank(document.Form1.txtDeliveryDt.value))
		                        {
                                    alert("Please specify Delivery Date!")
                                    document.Form1.txtDeliveryDt.focus();
                                    return false;    
		                        }

		                    if(IsBlank(document.Form1.txtConfirmDelDt.value))
		                        {
                                    alert("Please specify Confirm Delivery Date!")
                                    document.Form1.txtConfirmDelDt.focus();
                                    return false;    
		                        }

		                    if(IsBlank(document.Form1.txtExFactory.value))
		                        {
                                    alert("Please specify Ex-Factory Date!")
                                    document.Form1.txtExFactory.focus();
                                    return false;    
		                        }
				        }
					jItemDtlStr = document.Form1.hdEDIDtlRowID.value 
			            + jFldSep + document.Form1.txtCustomerItemRef.value 
			            + jFldSep + document.Form1.txtItemNo.value 
			            + jFldSep + document.Form1.hdItemID.value 
			            + jFldSep + document.Form1.hdIsColor.value 
			            + jFldSep + document.Form1.txtItemDescr.value 
			            + jFldSep + document.Form1.txtVendorItemRef.value 
			            + jFldSep + document.Form1.txtBarcode.value 
			            + jFldSep + document.Form1.txtColorName.value 
			            + jFldSep + document.Form1.hdColorID.value
			            + jFldSep + document.Form1.txtQty.value
			            + jFldSep + document.Form1.txtPrice.value
			            + jFldSep + document.Form1.txtLDP.value
			            + jFldSep + document.Form1.txtIPQty.value
			            + jFldSep + document.Form1.txtOPQty.value
			            + jFldSep + document.Form1.txtDeliveryDt.value
			            + jFldSep + document.Form1.txtConfirmDelDt.value
			            + jFldSep + document.Form1.txtExFactory.value
			            + jFldSep + document.Form1.txtShipModeName.value
			            + jFldSep + document.Form1.hdShipModeID.value
			            + jFldSep + document.Form1.txtPortofLoadingName.value
			            + jFldSep + document.Form1.hdPortofLoadingID.value
			            + jFldSep + document.Form1.txtPortofDischargeName.value
			            + jFldSep + document.Form1.hdPortofDischargeID.value
			            + jFldSep + document.Form1.txtDestination.value
			            + jFldSep + objStatus.value
			            + jFldSep + objUserAction.value
			            + jFldSep + document.Form1.txtUnitName.value
			            + jFldSep + document.Form1.hdUnitID.value
                        + jFldSep + document.Form1.txtCustComm.value
                        + jFldSep + document.Form1.txtVenComm.value
                        + jFldSep + document.Form1.txtAgentComm.value
                        + jFldSep + document.Form1.hdCustComm.value
                        + jFldSep + document.Form1.hdVenComm.value
                        + jFldSep + document.Form1.hdAgentComm.value
                        + jFldSep + SizeWiseQty(0);

				}
			else
				{
					for(i=0;i<document.Form1.hdItemID.length;i++)
						{
                            objUserAction = eval('document.Form1.hdAction' + i);
                            objStatus = eval('document.Form1.hdStatus' + i);

						    if(jAction > 0 && objStatus.value != 50 && allTrim(objUserAction.value) != 'SKIP')
						        {
				                    if(getNumeric(document.Form1.hdColorID[i].value) > 0 && IsBlank(document.Form1.hdColorID[i].value) )
				                        {
                                            alert("Please specify Color!")
                                            document.Form1.txtCustomerItemRef[i].focus();
                                            return false;    
				                        }
				                    if(getNumeric(document.Form1.txtQty[i].value) <= 0)
				                        {
                                        <% if Trim(dtEDIHdr.Rows(0)("EDIProfileID")) <> "DEL0000001" Then %>
                                            alert("Please specify Order Quantity!")
                                            document.Form1.txtQty[i].focus();
                                            return false;
                                        <%End If %>    
				                        }

				                    if(IsBlank(document.Form1.txtDeliveryDt[i].value))
				                        {
                                            alert("Please specify Delivery Date!")
                                            document.Form1.txtDeliveryDt[i].focus();
                                            return false;    
				                        }

				                    if(IsBlank(document.Form1.txtConfirmDelDt[i].value))
				                        {
                                            alert("Please specify Confirm Delivery Date!")
                                            document.Form1.txtConfirmDelDt[i].focus();
                                            return false;    
				                        }

				                    if(IsBlank(document.Form1.txtExFactory[i].value))
				                        {
                                            alert("Please specify Ex-Factory Date!")
                                            document.Form1.txtExFactory[i].focus();
                                            return false;    
				                        }
						        }
							jItemDtlStr += ((IsBlank(jItemDtlStr)) ? '' : '|~!') 
					            + document.Form1.hdEDIDtlRowID[i].value 
					            + jFldSep + document.Form1.txtCustomerItemRef[i].value 
					            + jFldSep + document.Form1.txtItemNo[i].value 
					            + jFldSep + document.Form1.hdItemID[i].value 
					            + jFldSep + document.Form1.hdIsColor[i].value 
					            + jFldSep + document.Form1.txtItemDescr[i].value 
					            + jFldSep + document.Form1.txtVendorItemRef[i].value 
					            + jFldSep + document.Form1.txtBarcode[i].value 
					            + jFldSep + document.Form1.txtColorName[i].value 
					            + jFldSep + document.Form1.hdColorID[i].value
					            + jFldSep + document.Form1.txtQty[i].value
					            + jFldSep + document.Form1.txtPrice[i].value
					            + jFldSep + document.Form1.txtLDP[i].value
					            + jFldSep + document.Form1.txtIPQty[i].value
					            + jFldSep + document.Form1.txtOPQty[i].value
					            + jFldSep + document.Form1.txtDeliveryDt[i].value
					            + jFldSep + document.Form1.txtConfirmDelDt[i].value
					            + jFldSep + document.Form1.txtExFactory[i].value
					            + jFldSep + document.Form1.txtShipModeName[i].value
					            + jFldSep + document.Form1.hdShipModeID[i].value
					            + jFldSep + document.Form1.txtPortofLoadingName[i].value
					            + jFldSep + document.Form1.hdPortofLoadingID[i].value
					            + jFldSep + document.Form1.txtPortofDischargeName[i].value
			                    + jFldSep + document.Form1.hdPortofDischargeID[i].value
					            + jFldSep + document.Form1.txtDestination[i].value
					            + jFldSep + objStatus.value
					            + jFldSep + objUserAction.value
					            + jFldSep + document.Form1.txtUnitName[i].value
					            + jFldSep + document.Form1.hdUnitID[i].value
                                + jFldSep + document.Form1.txtCustComm[i].value
                                + jFldSep + document.Form1.txtVenComm[i].value
                                + jFldSep + document.Form1.txtAgentComm[i].value
                                + jFldSep + document.Form1.hdCustComm[i].value
                                + jFldSep + document.Form1.hdVenComm[i].value
                                + jFldSep + document.Form1.hdAgentComm[i].value
                                + jFldSep + SizeWiseQty(i);

					         }
				}
				
            document.Form1.hdSaveItemDtl.value = jItemDtlStr;
			return true;
		}	

		//========================= Form Level Functions ==================================
        function DeptSelected()
            {
                <% If blnIsTnA Then Response.Write("return;" & vbNewLine) %>
                
                var jReturnValue='';
                jReturnValue = POEDIEntry.GetComboValue('01', '<%=dtEDIHdr.Rows(0).Item("CustomerID")%>', document.Form1.cboDept.value, '<%=dtEDIHdr.Rows(0).Item("DeptName")%>', '');

                if(jReturnValue != null);
                    {
                        FillComboString(document.Form1.cboMR, jReturnValue.value, document.Form1.hdTeamID.value);
                        document.Form1.cboMR.disabled = document.Form1.cboMR.length < 2;
                        MRSelected();
                    }
            }

        function MRSelected()
            {
                <% If blnIsTnA Then Response.Write("return;" & vbNewLine) %>

                var jReturnValue='';
                jReturnValue = POEDIEntry.GetComboValue('99', document.Form1.cboMR.value, '', '', '');

                if(jReturnValue != null);
                    {
                        FillComboString(document.Form1.cboTeam, jReturnValue.value, document.Form1.hdMRID.value);
                        document.Form1.cboTeam.disabled = document.Form1.cboTeam.length < 2;
                        TeamSelected();
                    }
            }

        function TeamSelected()
            {
                <% If blnIsTnA Then Response.Write("return;" & vbNewLine) %>
            
                LoadSubTeam(document.Form1.cboQR, document.Form1.cboTeam.value, '03', document.Form1.hdQRID)
                LoadSubTeam(document.Form1.cboLR, document.Form1.cboTeam.value, '02', document.Form1.hdLRID)
                LoadSubTeam(document.Form1.cboQPA, document.Form1.cboTeam.value, '04', document.Form1.hdQPAID)
            }

        function LoadSubTeam(cboObj, TeamID, TeamType, hdObj)
            {
                var jReturnValue='';
                jReturnValue = POEDIEntry.GetComboValue(TeamType, TeamID, '', '', '');
                if(jReturnValue != null);
                    {
                        FillComboString(cboObj, jReturnValue.value, hdObj.value);
                        cboObj.disabled = cboObj.length < 2;
                    }
            }

        function VendorSelected()
            {
                if(IsBlank(document.Form1.txtVendor2.value)) return;
                
                document.Form1.txtVendor.value = document.Form1.txtVendor2.value;
                document.Form1.txtVendor2.value = '';

                if (IsBlank(document.Form1.hdVendorID.value)) return;

                var jReturnValue='';
                jReturnValue = POEDIEntry.GetComboValue('98', document.Form1.hdVendorID.value, '', '', '[Not Selected]');

                if(jReturnValue != null);
                    {
                        FillComboString(document.Form1.cboVendorContact, jReturnValue.value, document.Form1.hdVendorContactID.value);
                        document.Form1.cboVendorContact.disabled = document.Form1.cboVendorContact.length < 2;
                    }
            }

        function BuyerPOSelected()
            {
                if(IsBlank(document.Form1.txtBuyerPOID2.value)) return;
                
                document.Form1.txtBuyerPOID2.value = '';
                if(document.Form1.btnUpdate != null) document.Form1.btnUpdate.click();
            }

		function GetShipTermDays()
		    {
		        var jShipTermDayString = '<%=strShipTermDays%>';
		        if(document.Form1.cboShipmentTerms == null || IsBlank(jShipTermDayString)) return;
		        var arrShipTermDay = jShipTermDayString.split("|");
		        if(document.Form1.cboShipmentTerms.selectedIndex < arrShipTermDay.length)
    		        document.Form1.txtShipTermDays.value = getInteger(arrShipTermDay[document.Form1.cboShipmentTerms.selectedIndex]);
                CalcAllExFactory();
		    }

        function ItemSelected(jIdx)
            {
			    if(document.Form1.hdItemID == null) return;

                var objItemID, objItemNo, objItemNo2, objItemDs, objIsColor;
			    if(document.Form1.hdItemID.length == null) 
			            {
			                objItemID = document.Form1.hdItemID;
			                objItemNo = document.Form1.txtItemNo;
			                objItemNo2 = document.Form1.txtItemNo2;
			                objItemDs = document.Form1.txtItemDescr;
			                objIsColor = document.Form1.hdIsColor;
			            }
			        else
			            {
			                objItemID = document.Form1.hdItemID[jIdx];
			                objItemNo = document.Form1.txtItemNo[jIdx];
			                objItemNo2 = document.Form1.txtItemNo2[jIdx];
			                objItemDs = document.Form1.txtItemDescr[jIdx];
			                objIsColor = document.Form1.hdIsColor[jIdx];

			            }

                if(IsBlank(objItemNo2.value)) return;
                
                var str, arr;
                // Set Item No & Descr
                str = objItemNo2.value;
                objItemNo2.value = '';

                arr = str.split('|');
                str = arr[1];
                arr = str.split('~');
                objItemNo.value = arr[0];
                objItemDs.value = strTrans(strTrans(arr[1], '<%=Chr(251)%>', '""'), '_', ' ');
                objIsColor.value = arr[4];
                
                // Set Item ID
                str = objItemID.value;
                arr = str.split('|');
                objItemID.value = arr[0];
                SetColorCell(jIdx);
                return;
            }

        function ProductSelected(jIdx)
            {
			    if(document.Form1.hdItemID == null) return;

                var strProdID='', strParam='', strReturnField='';
			    if(document.Form1.hdItemID.length == null) 
			            {
			                if(IsBlank(document.Form1.txtProdDescr.value)) return;

			                strProdID = document.Form1.hdProdID.value; 
			                strParam = document.Form1.txtCustomerItemRef.value 
			                    + '!~|' + strTrans(document.Form1.hdCustomerItemDescr.value,'&','$!');
			                strReturnField = 'document.Form1.hdItemID'
			                    + '!~|' + 'document.Form1.txtItemNo2'

			                document.Form1.txtProdDescr.value = '';
			                document.Form1.hdProdID.value = '';
			            }
			        else
			            {
			                if(IsBlank(document.Form1.txtProdDescr[jIdx].value)) return;

			                strProdID = document.Form1.hdProdID[jIdx].value; 
			                strParam = document.Form1.txtCustomerItemRef[jIdx].value 
			                    + '!~|' + encodeURIComponent(strTrans(document.Form1.hdCustomerItemDescr[jIdx].value,'&','$!'));
			                strReturnField = 'document.Form1.hdItemID['+jIdx+']'
			                    + '!~|' + 'document.Form1.txtItemNo2['+jIdx+']'

			                document.Form1.txtProdDescr[jIdx].value = '';
			                document.Form1.hdProdID[jIdx].value = '';
			            }

                if(IsBlank(strProdID) || IsBlank(strParam)) return;
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=&Mode=1&ProdID="+strProdID+"&Param="+strParam+"&ReturnField="+strReturnField+"","_blank","toolbar=no, status=yes, scrollbars");
            }

    	function SetColorCell(jIdx)
    	    {
			    if(document.Form1.hdItemID == null) return;

                var objColorName, objColorHelp, objIsColor;
			    if(document.Form1.hdItemID.length == null) 
			            {
			                objColorName = document.Form1.txtColorName;
			                objColorHelp = document.all.imgColorHelp;
			                objIsColor = document.Form1.hdIsColor;
			            }
			        else
			            {
			                objColorName = document.Form1.txtColorName[jIdx];
			                objColorHelp = document.all.imgColorHelp[jIdx];
			                objIsColor = document.Form1.hdIsColor[jIdx];

			            }

    	        objColorName.style.visibility = ( getInteger(objIsColor.value) == 1 ? '' : 'hidden');
    	        objColorHelp.style.visibility = ( getInteger(objIsColor.value) == 1 ? '' : 'hidden');
            }

    	function CopyDeliveryDate(jIdx)
    	    {

			    if(document.Form1.hdItemID == null) return;

                var objDeliveryDt, objConfirmDelDt;
			    if(document.Form1.hdItemID.length == null) 
			            {
			                objDeliveryDt = document.Form1.txtDeliveryDt;
			                objConfirmDelDt = document.Form1.txtConfirmDelDt;
			            }
			        else
			            {
			                objDeliveryDt = document.Form1.txtDeliveryDt[jIdx];
			                objConfirmDelDt = document.Form1.txtConfirmDelDt[jIdx];
			            }

    	        checkDate(objDeliveryDt,<%=intDtFormat %>,0);
    	        if(!IsBlank(objDeliveryDt.value) && IsBlank(objConfirmDelDt.value)) 
    	            {
    	                objConfirmDelDt.value = objDeliveryDt.value;
    	                CalcExFactory(jIdx);
    	            }
    	    }    
    	    
    	function CalcExFactory(jIdx)
    	    {
                var objConfirmDelDt, objExFactory;
			    if(document.Form1.hdItemID.length == null) 
			            {
			                objConfirmDelDt = document.Form1.txtConfirmDelDt;
			                objExFactory = document.Form1.txtExFactory;
			            }
			        else
			            {
			                objConfirmDelDt = document.Form1.txtConfirmDelDt[jIdx];
			                objExFactory = document.Form1.txtExFactory[jIdx];
			            }

    	        checkDate(objConfirmDelDt,<%=intDtFormat %>,0);
    	        if(!IsBlank(objConfirmDelDt.value)) 
    	            {
     	                var intdays = getInteger(document.Form1.txtShipTermDays.value) + getInteger(document.Form1.txtPadding.value);
   	                    objExFactory.value = AddDaysToDate(objConfirmDelDt.value, 0-intdays, <%=intDtFormat%>);
    	            }
    	    }    

    	function CalcAllExFactory()
    	    {
                var i;
                document.Form1.txtPadding.value = getInteger(document.Form1.txtPadding.value);
			    if(document.Form1.hdItemID.length == null) 
			            {
                            if(!IsBlank(document.Form1.txtConfirmDelDt.value)) 
                                {
                                    var intdays = getInteger(document.Form1.txtShipTermDays.value) + getInteger(document.Form1.txtPadding.value);
                                    document.Form1.txtExFactory.value = AddDaysToDate(document.Form1.txtConfirmDelDt.value, 0-intdays, <%=intDtFormat%>);
                                }
			            }
			        else
			            {
			                for(i=0;i<document.Form1.txtConfirmDelDt.length;i++)
			                    {
    	                            if(!IsBlank(document.Form1.txtConfirmDelDt[i].value)) 
    	                                {
     	                                    var intdays = getInteger(document.Form1.txtShipTermDays.value) + getInteger(document.Form1.txtPadding.value);
   	                                        document.Form1.txtExFactory[i].value = AddDaysToDate(document.Form1.txtConfirmDelDt[i].value, 0-intdays, <%=intDtFormat%>);
    	                                }
			                    }
			            }
    	    }    

        function PortofDischargeSelected(jIdx)
            {
			    if(document.Form1.hdItemID == null) return;

                var objPortofDischargeName, objPortofDischargeName2, objDestination;
			    if(document.Form1.hdItemID.length == null) 
			            {
			                objPortofDischargeName = document.Form1.txtPortofDischargeName;
			                objPortofDischargeName2 = document.Form1.txtPortofDischargeName2;
			                objDestination = document.Form1.txtDestination;
			            }
			        else
			            {
			                objPortofDischargeName = document.Form1.txtPortofDischargeName[jIdx];
			                objPortofDischargeName2 = document.Form1.txtPortofDischargeName2[jIdx];
			                objDestination = document.Form1.txtDestination[jIdx];
			            }

                if(IsBlank(objPortofDischargeName2.value)) return;
               
                objPortofDischargeName.value = objPortofDischargeName2.value;
                objPortofDischargeName2.value = '';

                if(IsBlank(objDestination.value))
                    objDestination.value = objPortofDischargeName.value; 
                return;
            }

        function SelectActionRadio(rdNo, rdVal)
            {
                var objRd, objHd;
                objRd = eval('document.Form1.rdAction' + rdNo);
                objHd = eval('document.Form1.hdAction' + rdNo);

                if(objRd == null) return;
                if(objRd.length == null) 
                    {
                        objRd.checked = true;
                        objHd.value = rdVal;
                        return;
                    }
                 var i;
               for(i=0;i<objRd.length;i++)
                    if(objRd[i].value == rdVal)
                        {
                            objRd[i].checked = true;
                            objHd.value = rdVal;
                            return;
                        }
            }

        function SelectStatusRadio(rdNo, rdVal)
            {
                var objRd, objHd;
                objRd = eval('document.Form1.rdStatus' + rdNo);
                objHd = eval('document.Form1.hdStatus' + rdNo);

                if(objRd == null) return;
                if(objRd.length == null) 
                    {
                        objRd.checked = true;
                        objHd.value = rdVal;
                        return;
                    }
                 var i;
               for(i=0;i<objRd.length;i++)
                    if(objRd[i].value == rdVal)
                        {
                            objRd[i].checked = true;
                            objHd.value = rdVal;
                            return;
                        }
            }

		//========================= Open Masters / Help ===================================
        function OpenHelp(jHelpID, jIDFld, jDsFld)
            {
            switch (jHelpID)
                {
                case 'ITHELP':
				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/MadeUpHelpList.aspx?HelpNo=70&IdField="+jIDFld+"&TextField="+jDsFld+"&TextAlso=T&FieldIndex=-1&LoadAll=1");
                        break;
                case 'POHELP':
                        window.open('EDIBuyerPOHelp.aspx?OptionID=<%=strOptionID%>&CustomerID=<%=dtEDIHdr.Rows(0).Item("CustomerID")%>&VendorID=<%=dtEDIHdr.Rows(0).Item("VendorID")%>'); 
                        break;
                case 'DATE':
                        ShowCalendar( 'D', jIDFld, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/"%>'); 
                        break;
                default:  
                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/helps/HelpForm.aspx?HelpNo="+jHelpID+"&IdField="+jIDFld+"&TextField="+jDsFld+"&TextAlso=T&SearchOn=&HelpType=&FieldIndex="); 
                        break;
                }   
            }  

    	function OpenItemHelp(jHelpID, jIdx, jIDFld, jDsFld)
			{
			    if(document.Form1.hdItemID == null) return;
                var jIDFld, jDsFld;
			    if(document.Form1.hdItemID.length != null) 
			            {
			                jIDFld += '['+jIdx+']';
			                jDsFld += '['+jIdx+']';
			            }
		        OpenHelp(jHelpID, jIDFld, jDsFld);
            }  

    	function OpenItemEntry(jIdx)
			{
			    if(document.Form1.hdItemID == null) return;

			    if(document.Form1.hdItemID.length == null) 
			            {
			                jRowID = document.Form1.hdItemID.value;
			            }
			        else
			            {
			                jRowID = document.Form1.hdItemID[jIdx].value;
			            }
	            if(IsBlank(jRowID)) return;
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=2&ProdID=&Param=","_blank","toolbar=no, status=yes, scrollbars");
            }  

    	function CallForm(jGenID,jRowID, jType, jType2, jType3)
			{
				switch (jGenID) {
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'ASSO' :     // Associate Master
    		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType="+jRowID+"&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
				    case 'VEN' :     // Vendor
				            if(IsBlank(jRowID)) return;
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'BPO':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID="+jRowID+"&Param=","_blank");
            				break;
            		case 'POI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=301015000&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				break;	           	
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEM' :     // Team
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=99&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'TEAM' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'ITEM' :     // Item
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'SET':
				            if(IsBlank(jRowID)) return;
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnATranx.aspx?OptionID=301016000&POItemRowID="+jRowID+"");
            				break;
            		case 'CAL':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID=301016000&POItemRowID="+jRowID+"");
            				break;
            		case 'COM':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=1&MoreParam="+jType3+"&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				break;
            		case 'POSHEET':       //  Generate PO Crystal Report
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jGenID+"");
            				break;		
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;

    	    }
		//=================================================================================
		//========================= Form Load Functions ===================================
		function Close()
			{
				window.close();
			}
		function pload()
			{
				GetShipTermDays();

				// Refresh Parent
				if(<%=intRefresh%> == 1 && window.opener != null && window.opener.document.Form1 != null)
				    {
	                    if(window.opener.document.Form1.btnSearchGo != null) 
	                        window.opener.document.Form1.btnSearchGo.click();
				    }
				if(<%=intCloseMe%>==1)	window.close();
			
			}

		//--------------------------------------------------
			
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' style="height:26">
					<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;EDI Customer Purchase Order</a></td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
					</td>
				</tr>
				<tr style="height:26">
                <td align="left" colspan="3" valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red" Width="100%"></asp:label>&nbsp;
					</td>	
					<td align="right" colspan="3" class="BorderRight BorderBottom" nowrap>&nbsp;
						<input type="submit" name="btnUpdate" id="btnUpdate" value="Save Mapping Details" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 160px; HEIGHT: 20px" tabindex='72'/>
						<input type="submit" name="btnProcess" id="btnProcess" value="Insert Purchase Order" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 160px; HEIGHT: 20px" tabindex='72'/>
					</td>			
				</tr>

		        <!----------- EDI Type, Profile, & Status --------------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="middle">&nbsp;EDI Type&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questions">
					    <%
					        Response.Write("" & dtEDIHdr.Rows(0).Item("EDITypeDs") & "")
					        Response.Write("<input type='hidden' value='" & iWorkType & "' id='hdWorkType' name='hdWorkType' />")
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">&nbsp;Profile&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions">
					    <%
					        Response.Write("" & dtEDIHdr.Rows(0).Item("ProfileName") & "")
					    %>
					&nbsp;</td>
					    <%
					        Dim strValue, strValue1, strTooltip As String
					        strTooltip = ""
					        If Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) Then
					            strValue = "Processed on" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recProcessDt"), intDtFormat, True, True)
					        ElseIf Not IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
					            strValue = "Skipped on" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recSkipDt"), intDtFormat, True, True)
					        ElseIf Val(dtEDIHdr.Rows(0).Item("IsMapped")) = 1 Then
					            strValue = "Mapped on" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recDt"), intDtFormat, True, True)
					        Else
					            strValue = "Pending" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recAddDt"), intDtFormat, True, True)
					            If Trim(dtEDIHdr.Rows(0).Item("MappingString")) <> "" And Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then 
					                strTooltip = "title='header=[Not Mapped] body=[" & Replace(Trim(dtEDIHdr.Rows(0).Item("MappingString")), "'", "&#039;") & "]'"
					            End If
					        End If

					        Response.Write("<td nowrap width='2%' " & strTooltip & " class='BorderRight BorderBottom questions Bold' valign='middle'>")
					        Response.Write("&nbsp;" & strValue & "")
					        Response.Write("&nbsp;</td>")
					    %>
					<td width="18%" nowrap class="BorderRight BorderBottom questions">
					    <%
					        Response.Write("" & strValue1 & "")
					    %>
					&nbsp;</td>
				</tr>

                <!----------- Company, Profile, & Status --------------------------------------------->
                <tr style="height: 22px">
                <td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">&nbsp;Company&nbsp;</td>
                <td width="38%" class="BorderRight BorderBottom questions" valign="top">
                <asp:dropdownlist id="cboCompany" runat="server"  Height="22" Width="100%" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
                <%
                   
                    If Trim(dtEDIHdr.Rows(0).Item("CompanyName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("CompanyName") & "&nbsp;</span>")
                %>
                &nbsp;</td>
                	<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">&nbsp;Revision Number&nbsp;</td>
                    <td  width="38%"class="BorderRight BorderBottom questions">
                    <%
                        Response.Write("<input type='text' class='InputNoBorder' value='" & Trim(dtEDIHdr.Rows(0).Item("RevisionNumber")) & "' id='txtRevisionNumber'  name='txtRevisionNumber' >")
                     %>
                    &nbsp;</td>
                    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">&nbsp;PO Category&nbsp;</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions">
                    <asp:dropdownlist id="cboPOCategory" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="17" valign="Top"></asp:dropdownlist>
                 <%
                   
                     Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("POCategoryName") & "&nbsp;</span>")
                %>
                    	&nbsp;</td>
                </tr>

		        <!----------- Customer, EDI File, & Imported On --------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="middle">&nbsp;Customer&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questions">
					    <%
					        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtEDIHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>&nbsp;" & dtEDIHdr.Rows(0).Item("MasterCustomerName") & "</a>")
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">&nbsp;EDI File&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions">
					    <%
					        If Trim(dtEDIHdr.Rows(0).Item("EDIFileName")) <> "" Then
					            strValue1 = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
					                & Trim(dtEDIHdr.Rows(0).Item("EDIFileID")) & "." & Trim(dtEDIHdr.Rows(0).Item("EDIFileExtn")) & Chr(34) & ")"
					            If Trim(dtEDIHdr.Rows(0).Item("FileIcon")) <> "" Then
					                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
					                    & "images/" & Trim(dtEDIHdr.Rows(0).Item("FileIcon"))
					                Response.Write("<img style='CURSOR: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strValue1 & "' />&nbsp;")
					            End If
					            Response.Write("<a class='questions' href='javascript:" & strValue1 & "'>" & dtEDIHdr.Rows(0).Item("EDIFileName") & "</a>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="middle">&nbsp;Imported on&nbsp;</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions">
					    <%
					        Response.Write("" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ImportDt"), intDtFormat, True, True) & "")
					    %>
					&nbsp;</td>
				</tr>

		        <!----------- Department, Buyer, & MR ------------------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">&nbsp;Department&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboDept" runat="server" onchange='javascript:DeptSelected()' Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboDept.Visible And cboDept.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboDept.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("DeptName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("DeptName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("DeptName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Buyer&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboBuyer" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboBuyer.Visible And cboBuyer.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboBuyer.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("BuyerName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("BuyerName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("BuyerName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('TEAM','','01')">M R</a>&nbsp;
					</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboMR" runat="server" onchange="javascript:MRSelected()" Height="22" Width="100%" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboMR.Visible And cboMR.Items.Count > 0 Then
					            Response.Write("<span class='" & IIf(blnIsTnA Or blnIsInspection Or blnIsInvoice, "ErrorMessage", "questions") & "'>&nbsp;" & cboMR.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        Response.Write("<input type='hidden' name='hdMRID' id='hdMRID' value='" & dtEDIHdr.Rows(0).Item("MRID") & "' />")
					        If Trim(dtEDIHdr.Rows(0).Item("MRName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("MRName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("MRName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
				</tr>

		        <!----------- Vendor, Contact Person, & Team ------------------------------------------>
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('ASSO','02')">Vendor</a>&nbsp;
					</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input type='text' id='txtVendor' name='txtVendor' maxlength='100' value='" & Replace(dtEDIHdr.Rows(0).Item("MasterVendorName"), "'", "&#39;") & "' readonly class='InputNoBorder " & IIf(blnIsInspection Or blnIsInvoice, "ErrorMessage", "AncHomePage") & "' style='cursor: pointer; width:75%;' onclick='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", document.Form1.hdVendorID.value )' />")
					        Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & dtEDIHdr.Rows(0).Item("VendorID") & "' />")
					        Response.Write("<input type='text' id='txtVendor2' name='txtVendor2' value='' readonly style='width:0px;height:0px' onfocus='javascript:VendorSelected()' />")
					        If intMode > 0 And Not (blnIsInspection Or blnIsInvoice) Then
					            Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "232" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ", " & Chr(34) & "txtVendor2" & Chr(34) & ")' alt='Select a Vendor ' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5'>")
					        End If

					        If Trim(dtEDIHdr.Rows(0).Item("VendorName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("VendorName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='Green'>&nbsp;" & dtPOHdr.Rows(0).Item("VendorName") & "</a>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Contact Person&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboVendorContact" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboVendorContact.Visible And cboVendorContact.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboVendorContact.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        Response.Write("<input type='hidden' name='hdVendorContactID' id='hdVendorContactID' value='" & dtEDIHdr.Rows(0).Item("VendorContactID") & "' />")
					        If Trim(dtEDIHdr.Rows(0).Item("VendorContactName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("VendorContactName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("VendorContactName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="Top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('TEAM','','99')">Team</a>&nbsp;
					</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboTeam" runat="server" onchange="javascript:TeamSelected" Height="22" Width="100%" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboTeam.Visible And cboTeam.Items.Count > 0 Then
					            Response.Write("<span class='" & IIf(blnIsTnA Or blnIsInspection Or blnIsInvoice, "ErrorMessage", "questions") & "'>&nbsp;" & cboTeam.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        Response.Write("<input type='hidden' name='hdTeamID' id='hdTeamID' value='" & dtEDIHdr.Rows(0).Item("TeamID") & "' />")
					        If Trim(dtEDIHdr.Rows(0).Item("TeamName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("TeamName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("TeamName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
				</tr>

		        <!----------- Ship To, Bill To, LC No. ---------------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">&nbsp;Ship To&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboShipTo" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboShipTo.Visible And cboShipTo.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboShipTo.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("ShipToName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("ShipToName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("ShipToName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Bill To&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboBillTo" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboBillTo.Visible And cboBillTo.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboBillTo.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("BillToName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("BillToName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("BillToName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="Top">&nbsp;PO Type&nbsp;</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboOrderType" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboOrderType.Visible And cboOrderType.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboOrderType.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & IIf(Val(dtPOHdr.Rows(0).Item("OrderType")) = 2, "Promotional", IIf(Val(dtPOHdr.Rows(0).Item("OrderType")) = 1, "Repeat", "Initial")) & "&nbsp;</span>")
					        End If
                        %>
					&nbsp;</td>
				</tr>
		        <!----------- Buyer PO No. Date, & Existing PO ID ------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">&nbsp;Buyer PO No.&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input type='text' id='txtBuyerPONo' name='txtBuyerPONo' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(IIf(Trim(dtEDIHdr.Rows(0).Item("MasterBuyerPONo")) = "", dtEDIHdr.Rows(0).Item("BuyerPONo"), dtEDIHdr.Rows(0).Item("MasterBuyerPONo")), "'", "&#39;") & "' style='width: 100%' TabIndex='2' />")
					        If Trim(dtEDIHdr.Rows(0).Item("BuyerPONo")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("BuyerPONo") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("BuyerPONo")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Date&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input id='txtBuyerPODt' name='txtBuyerPODt' type='text' value='" & CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtEDIHdr.Rows(0).Item("MasterBuyerPODt")), dtEDIHdr.Rows(0).Item("BuyerPODt"), dtEDIHdr.Rows(0).Item("MasterBuyerPODt")), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' " & IIf(intMode > 0, "", " readOnly ") & " class='InputBorder' style='width:90px' TabIndex='3' />")
					        If intMode > 0 Then
					            Response.Write("<img style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtBuyerPODt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' />")
					        End If
					        If Not IsDBNull(dtEDIHdr.Rows(0).Item("BuyerPODt")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("BuyerPODt"), intDtFormat, True, True) & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(0).Item("BuyerPODt"), intDtFormat, True, True) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Existing PO&nbsp;</td>
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input id='hdBuyerPOID' name='hdBuyerPOID' type='hidden' value='" & Trim(dtEDIHdr.Rows(0).Item("BuyerPOID")) & "' />")
					        Response.Write("<input type='text' id='txtBuyerPOID2' name='txtBuyerPOID2' value='' readonly style='width:0px;height:0px' onfocus='javascript:BuyerPOSelected()' />")
					        If dtPOHdr.Rows.Count > 0 Then
					            strValue = IIf(dtPOHdr.Rows(0).Item("Status") = "65", "Closed", IIf(dtPOHdr.Rows(0).Item("Status") = "50", "Cancel", IIf(dtPOHdr.Rows(0).Item("Status") = "20", "On Hold", "")))
					            Response.Write("&nbsp;<a class='Green' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("BuyerPOID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")'>")
					            Response.Write("" & FrontObject.removeZeros(dtEDIHdr.Rows(0).Item("BuyerPOID"), 3) & "</a>")
					            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & strValue & "</sup></span>")

					            Response.Write("<br /><input type='checkbox' name='chkNewPO' id='chkNewPO' value='1' " & IIf(intMode > 0, "", " disabled") & " " & IIf(dtEDIHdr.Rows(0).Item("NewPO") > 0, " checked ", "") & " />")
					            If intMode > 0 Then Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkNewPO)'>")
					            Response.Write("Mark it NEW</a>")
					            If intMode > 0 And blnLinkAnyPO And Trim(dtEDIHdr.Rows(0).Item("CustomerID")) <> "" And Trim(dtEDIHdr.Rows(0).Item("VendorID")) <> "" Then Response.Write("<br />&nbsp;<a class='questions' href='javascript:OpenHelp(" & Chr(34) & "POHELP" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'>Link to another PO</a>")
					        Else
					            Response.Write("&nbsp;<span class='ErrorMessage Bold'>New PO</span>")
					            If intMode > 0 And blnLinkAnyPO And Trim(dtEDIHdr.Rows(0).Item("CustomerID")) <> "" And Trim(dtEDIHdr.Rows(0).Item("VendorID")) <> "" Then Response.Write("<br />&nbsp;<a class='questions' href='javascript:OpenHelp(" & Chr(34) & "POHELP" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'>Link to an existing PO</a>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("NewPOID")) <> "" Then
					            Response.Write("<br />&nbsp;<span class='questions'>Saved to:</span>")
					            Response.Write("&nbsp;<a class='ErrorMessage Bold' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("NewPOID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")'>")
					            Response.Write("" & FrontObject.removeZeros(dtEDIHdr.Rows(0).Item("NewPOID"), 3) & "</a>")
					        End If
                        %>
					&nbsp;</td>
				</tr>
                <%If iWorkType > 0 Then%>
                <tr>
                    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Vendor Acceptance Status&nbsp;</td>
                    <td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
                        <asp:dropdownlist id="cboVendAcceptStatus" runat="server"  Height="22" Width="100%" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
                        <%                   
                            If Trim(dtEDIHdr.Rows(0).Item("VendorAcceptStatusDs")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("VendorAcceptStatusDs") & "&nbsp;</span>")
                        %>
                        &nbsp;
                    </td> 
                    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Vendor Acceptance Date&nbsp;</td>
                    <td width="18%" colspan="3" nowrap class="BorderRight BorderBottom questions" valign="top">
                    <%
                        Response.Write("<input id='txtVenAcceptDt' name='txtVenAcceptDt' type='text' value='" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("VendorAcceptDate"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' " & IIf(intMode > 0, "", " readOnly ") & " class='InputBorder' style='width:90px' TabIndex='3' />")
                        If intMode > 0 Then
                            Response.Write("<img style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtVenAcceptDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' />")
                        End If
                        If Not IsDBNull(dtEDIHdr.Rows(0).Item("VendorAcceptDate")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("VendorAcceptDate"), intDtFormat, True, True) & "&nbsp;</span>")
                        If dtPOHdr.Rows.Count > 0 Then
                            Response.Write("<br /><span class='Green'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(0).Item("VendorAcceptDate"), intDtFormat, True, True) & "&nbsp;</span>")
                        End If
					%>
                    </td>
                </tr>
                <%End If %>

                <%If iWorkType > 0 Then%>
                <tr>
                    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Product&nbsp;</td>
                    <td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
                        <asp:dropdownlist id="cboProduct" runat="server"  Height="22" Width="100%" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>                        
                    </td> 
                    <td nowrap width="2%" colspan="4" class="BorderRight BorderBottom questions" valign="top">&nbsp;&nbsp;</td>                   
                </tr>
                <%End If %>
			</table>
			<!--===============================================================================================-->


			<!--========== Item Details =======================================================================-->
			    <%
			        DiplayItemGrid()
			        POCalCulationHTML()
			    %>
			<!--===============================================================================================-->
			
		    <table cellpadding="1" cellspacing="0" width="100%" border="0">
			    <tr class="silver" style="height:22">
				    <td nowrap align="left" colspan="5" class='BorderLeftSilver BorderRight BorderTopSilver'>
				        <a id="A2" class="questions Bold SmallCaps" href="#Top">&nbsp;More Detail(s)</a>
			   	    </td>
				    <td align="right" valign="middle" class='BorderRightSilver BorderTopSilver'>&nbsp;&nbsp;<a href="#Top" class="AncHomePage XXSmall">Top</a>&nbsp;</td>
			    </tr>

                <%
                    If iWorkType > 0 Then
                        Response.Write("<tr style='height: 22px'>")
                        Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom questions' valign='top'>&nbsp;Customer Code&nbsp;</td>")
                        Response.Write("<td width='38%' class='BorderRight BorderBottom questions' valign='top'>")
                        Response.Write("<input type='text' class='InputNoBorder' value='" & Trim(dtEDIHdr.Rows(0).Item("CustomerCode")) & "' id='txtCustomerCode'  name='txtCustomerCode' >")
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questions' valign='top'>Forwarder</td>")
                        Response.Write("<td width='38%' class='BorderRight BorderBottom questions' valign='top'>")
                        %>
                        <asp:dropdownlist id="cboForwarder" runat="server" Height="22" Width="100%" CssClass="questext2" TabIndex="117"></asp:dropdownlist>
			            <%
			                If Not cboForwarder.Visible And cboForwarder.Items.Count > 0 Then
			                    Response.Write("&nbsp;<span class='questext2'>" & cboForwarder.SelectedItem.Text & "</span>&nbsp;")
			                ElseIf Not cboForwarder.Visible Then
			                    Response.Write("&nbsp;")
                            End If
			            %>
                       
                        <%
                            If Trim(dtEDIHdr.Rows(0).Item("ForwarderName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("ForwarderName") & "&nbsp;</span>")
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questions' valign='top'>Warehouse</td>")
                        Response.Write("<td width='18%' class='BorderRight BorderBottom questions' valign='top'>")
                       %>
                       <asp:dropdownlist id="cboWareHause" runat="server" Height="22" Width="45%" CssClass="questext2" TabIndex="114"  ></asp:dropdownlist>
			            <%
			                If Not cboWareHause.Visible And cboWareHause.Items.Count > 0 Then
			                    Response.Write("&nbsp;" & cboWareHause.SelectedItem.Text & "&nbsp;")
			                ElseIf Not cboWareHause.Visible Then
			                    Response.Write("&nbsp;")
			                End If
			            %>
                       <%
                           If Trim(dtEDIHdr.Rows(0).Item("WareHouseName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("WareHouseName") & "&nbsp;</span>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        
                        Response.Write("<tr style='height: 22px'>")
                        Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom questions' valign='top'>&nbsp;Container&nbsp;</td>")
                            Response.Write("<td width='38%' class='BorderRight BorderBottom questions' valign='top'>")
                        %>
                        <asp:dropdownlist id="cboContainer"  runat="server" Height="22" Width="45%" CssClass="questext2" TabIndex="123"></asp:dropdownlist>
			            <%
			                If Not cboContainer.Visible And cboContainer.Items.Count > 0 Then
			                    Response.Write("&nbsp;<span class='questext2'>" & cboContainer.SelectedItem.Text & "</span>&nbsp;")
			                ElseIf Not cboContainer.Visible Then
			                    Response.Write("&nbsp;")
                            End If
			            %>
                        <%   
                            If Trim(dtEDIHdr.Rows(0).Item("ContainerName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("ContainerName") & "&nbsp;</span>")
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questions' valign='top'>NotifyParty I</td>")
                        Response.Write("<td width='38%' class='BorderRight BorderBottom questions' valign='top'>")
                        %>
                        	<asp:dropdownlist id="cboNotify1" runat="server" Height="22" Width="45%" CssClass="questext2" TabIndex="114" onchange="javascript:ValidateNotify();"></asp:dropdownlist>
			            <%
			                If Not cboNotify1.Visible And cboNotify1.Items.Count > 0 Then
			                    Response.Write("&nbsp;" & cboNotify1.SelectedItem.Text & "&nbsp;")
			                ElseIf Not cboNotify1.Visible Then
			                    Response.Write("&nbsp;")
                            End If
			            %>
                        <%
                            If Trim(dtEDIHdr.Rows(0).Item("NotifyID1Name")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("NotifyID1Name") & "&nbsp;</span>")
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questions' valign='top'>NotifyParty II</td>")
                        Response.Write("<td width='18%' class='BorderRight BorderBottom questions' valign='top'>")
                       %>
                       <asp:dropdownlist id="cboNotify2" runat="server" Height="22" Width="45%" CssClass="questext2" TabIndex="114" onchange="javascript:ValidateNotify();" ></asp:dropdownlist>
			            <%
			                If Not cboNotify2.Visible And cboNotify2.Items.Count > 0 Then
			                    Response.Write("&nbsp;" & cboNotify2.SelectedItem.Text & "&nbsp;")
			                ElseIf Not cboNotify2.Visible Then
			                    Response.Write("&nbsp;")
			                End If
			            %>
                       <%
                           If Trim(dtEDIHdr.Rows(0).Item("NotifyID2Name")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("NotifyID2Name") & "&nbsp;</span>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        
                        Response.Write("<tr style='height: 22px'>")
                        Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom questions' valign='top'>&nbsp;Weight&nbsp;</td>")
                        Response.Write("<td width='38%' class='BorderRight BorderBottom questions' valign='top'>")
                        Response.Write("<input type='text' id='txtTotalWeight' name='txtTotalWeight' value='" & Format(dtEDIHdr.Rows(0).Item("Weight"), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder questext2' style='width:90px;text-align:right' TabIndex='132' />")
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questions' valign='top'>WeightUnit</td>")
                           Response.Write("<td width='38%' class='BorderRight BorderBottom questions' valign='top'>")
                           
                           Response.Write("<select id='cboWeightUnit' name='cboWeightUnit' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboWeightUnit" & "','" & "hdWeightUnit" & "');>")
                           Response.Write("<option value='1'>Kgs </option><option value='0'>Lbs</option></select>")
                           Response.Write("<input type='hidden' name='hdWeightUnit' id='hdWeightUnit' value='" & Val(dtEDIHdr.Rows(0).Item("WeightUnit")) & "' />")
                           
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questions' valign='top'>CBM</td>")
                        Response.Write("<td width='18%' class='BorderRight BorderBottom questions' valign='top'>")
                        Response.Write("<input type='text' id='txtCBM' name='txtCBM' value='" & Format(dtEDIHdr.Rows(0).Item("CBM"), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder questext2' style='width:90px;text-align:right' TabIndex='132' />")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        
                    End If
                 %>

		        <!----------- Order Type, Currency, & QR ------------------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">&nbsp;LC No.&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input type='text' id='txtLCNo' name='txtLCNo' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(IIf(Trim(dtEDIHdr.Rows(0).Item("MasterLCNo")) = "", dtEDIHdr.Rows(0).Item("LCNo"), dtEDIHdr.Rows(0).Item("MasterLCNo")), "'", "&#39;") & "' style='width: 100%' maxlength='50' TabIndex='2' />")
					        If Trim(dtEDIHdr.Rows(0).Item("LCNo")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("LCNo") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("LCNo")) & "&nbsp;</span>")
					        End If
					    %>
					</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('180','','')">Currency</a>&nbsp;
					</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboCurrency" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboCurrency.Visible And cboCurrency.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboCurrency.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("CurrencyName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("CurrencyName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("CurrencyName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('TEAM','','03')">Q R</a>&nbsp;
					</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboQR" runat="server" Height="22" Width="120px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboQR.Visible And cboQR.Items.Count > 0 Then
					            Response.Write("<span class='" & IIf(blnIsTnA Or blnIsInspection Or blnIsInvoice, "ErrorMessage", "questions") & "'>&nbsp;" & cboQR.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        Response.Write("<input type='hidden' name='hdQRID' id='hdQRID' value='" & dtEDIHdr.Rows(0).Item("QRID") & "' />")
					        If Trim(dtEDIHdr.Rows(0).Item("QRName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("QRName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("QRName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
				</tr>

		        <!----------- Price Term, Payment Term, & LR ------------------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('165','','')">Price<br />&nbsp;Term</a>&nbsp;
					</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboPriceTerm" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboPriceTerm.Visible And cboPriceTerm.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboPriceTerm.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("PriceTermName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("PriceTermName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("PriceTermName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('170','','')">Payment<br />&nbsp;Term</a>&nbsp;
					</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboPayTerm" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboPayTerm.Visible And cboPayTerm.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboPayTerm.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("PayTermName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("PayTermName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("PayTermName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('TEAM','','02')">L R</a>&nbsp;
					</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboLR" runat="server" Height="22" Width="120px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboLR.Visible And cboLR.Items.Count > 0 Then
					            Response.Write("<span class='" & IIf(blnIsTnA Or blnIsInspection Or blnIsInvoice, "ErrorMessage", "questions") & "'>&nbsp;" & cboLR.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        Response.Write("<input type='hidden' name='hdLRID' id='hdMRID' value='" & dtEDIHdr.Rows(0).Item("LRID") & "' />")
					        If Trim(dtEDIHdr.Rows(0).Item("LRName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("LRName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("LRName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
				</tr>

		        <!----------- PO Level, Season, & QPA ----------------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('350','','')">PO<br />&nbsp;Level</a>&nbsp;
					</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboPOLevel" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboPOLevel.Visible And cboPOLevel.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboPOLevel.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("POLevelName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("POLevelName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("POLevelName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Season&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboSeason" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboSeason.Visible And cboSeason.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboSeason.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        If Trim(dtEDIHdr.Rows(0).Item("SeasonName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("SeasonName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("SeasonName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('TEAM','','04')">Q P A</a>&nbsp;
					</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboQPA" runat="server" Height="22" Width="120px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboQPA.Visible And cboQPA.Items.Count > 0 Then
					            Response.Write("<span class='" & IIf(blnIsTnA Or blnIsInspection Or blnIsInvoice, "ErrorMessage", "questions") & "'>&nbsp;" & cboQPA.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        Response.Write("<input type='hidden' name='hdQPAID' id='hdQPAID' value='" & dtEDIHdr.Rows(0).Item("QPAID") & "' />")
					        If Trim(dtEDIHdr.Rows(0).Item("QPAName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("QPAName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("QPAName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
				</tr>

		        <!----------- Ship Term, Days, & Padding ---------------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">
					    &nbsp;<a class="AncHomePage" href="javascript:CallForm('160','')">Shipment<br />&nbsp;Term</a>&nbsp;
					</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
						<asp:dropdownlist id="cboShipmentTerms" onchange="GetShipTermDays()" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%
					        If Not cboShipmentTerms.Visible And cboShipmentTerms.Items.Count > 0 Then
					            Response.Write("<span class='questions'>&nbsp;" & cboShipmentTerms.SelectedItem.Text & "&nbsp;</span>")
					        End If
					        Response.Write("<input type='hidden' name='hdShipmentTermsID' id='hdShipmentTermsID' value='" & dtEDIHdr.Rows(0).Item("ShipmentTermsID") & "' />")
					        If Trim(dtEDIHdr.Rows(0).Item("ShipmentTermsName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("ShipmentTermsName") & "&nbsp;</span>")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("ShipmentTermsName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Ship<br />&nbsp;Term<br />&nbsp;Days&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input type='text' id='txtShipTermDays' name='txtShipTermDays' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='' style='width: 80px; text-align:right' TabIndex='2' readonly />")
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="Top">&nbsp;Padding<br />&nbsp;Days&nbsp;
					</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input type='text' id='txtPadding' name='txtPadding' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & dtEDIHdr.Rows(0).Item("PaddingDays") & "' style='width: 80px; text-align:right' TabIndex='2' onblur='CalcAllExFactory()' />")
					        If dtPOHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("PaddingDays")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
				</tr>

		    </table>
			<!--===============================================================================================-->

			<!--===== PO Level Remarks ========================================================================-->
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
			    <tr class="silver" style="height:22">
				    <td nowrap align="left" colspan="5">
				        <a id="A1" class="questions Bold SmallCaps" href="#Top">&nbsp;PO Remarks</a>
			   	    </td>
				    <td align="right" valign="middle">&nbsp;&nbsp;<a href="#Top" class="AncHomePage XXSmall">Top</a>&nbsp;</td>
			    </tr>
                <tr>
					<td colspan="6" class="BorderLeft BorderRight BorderBottom" width="100%" valign="Top">
						<%
						    Response.Write("<textarea id='txtPORemarks' name='txtPORemarks' TabIndex='89' rows='5' class='inputNoBorder questions' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' >" & Replace(IIf(Trim(dtEDIHdr.Rows(0).Item("PORemarks")) <> "", Trim(dtEDIHdr.Rows(0).Item("PORemarks")), dtEDIHdr.Rows(0).Item("MasterPORemarks")), "'", "&#039;") & "</textarea>")
                        %>					
					</td>
				</tr>
			    <%
			        If Trim(dtEDIHdr.Rows(0).Item("PORemarks")) <> "" Then
			            Response.Write("<tr><td colspan='6' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
			            Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PORemarks")) & "&nbsp;</span></td>")
			            Response.Write("</tr>")
			        End If
			        If dtPOHdr.Rows.Count > 0 Then
			            If Trim(dtPOHdr.Rows(0).Item("PORemarks")) <> "" Then
			                Response.Write("<tr><td colspan='6' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
			                Response.Write("<span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("PORemarks")) & "&nbsp;</span></td>")
			                Response.Write("</tr>")
			            End If
			        End If
			    %>
			</table>
			<!--===============================================================================================-->
		   	<table cellpadding="0" cellspacing="0" width="100%" border="0">
				<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>
				<tr>
					<td class="BorderPageBottom silver XXSmall Italic" style="height:20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<td class="BorderPageBottom silver XXSmall Italic" align='right'>
						<%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
					</td>
				</tr>
			</table>	
			<input type="hidden" name="hdSaveItemDtl" id="hdSaveItemDtl" />
		    <!-- ----------------------------------------------------------------------- -->
        </form>
	</body>
</html>
