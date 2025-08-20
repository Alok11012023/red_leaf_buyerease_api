<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.DSREDIEntry" CodeFile="DSREDIEntry.aspx.vb"  validateRequest="false" EnableEventValidation="false" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPoedientry" runat="server">
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
	    function toggleTable(iRowID) 
        {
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
                //if(!SaveInvPack(jMode)) return false;                
                if(!InvoicePackDetails_Save()) return false;
                
                return true;            
            }
	    function SaveItemDetails(jAction)
		{debugger;
			var i, jFldSep='!~|', jItemDtlStr='';

			if(document.Form1.hdItemID == null) return true;
			
			if(document.Form1.hdItemID.length == null)
				{
//                    objUserAction = eval('document.Form1.hdAction' + 0);
//                    objStatus = eval('document.Form1.hdStatus' + 0);

//				    if(jAction>0 && objStatus.value != 50 && allTrim(objUserAction.value) != 'SKIP')
//				        {		                    
		                    if(getNumeric(document.Form1.txtQty.value) <= 0)
		                        {

                                <% if Trim(dtEDIHdr.Rows(0)("EDIProfileID")) <> "DEL0000001" Then %>
                                    alert("Please specify Order Quantity!")
                                    document.Form1.txtQty.focus();
                                    return false;
                                <%End If %>
		                        }		                   
//				        }
					jItemDtlStr = document.Form1.hdEDIDtlRowID.value 
			            + jFldSep + document.Form1.txtItemNo.value 
			            + jFldSep + document.Form1.hdItemID.value 			           
			            + jFldSep + document.Form1.txtQty.value
			            + jFldSep + document.Form1.txtPrice.value
                        + jFldSep + document.Form1.txtContainer.value
                        + jFldSep + document.Form1.txtBuyerPONo.value
                        + jFldSep + document.Form1.cboContType.options[document.Form1.cboContType.selectedIndex].value
                        ;
				}
			else
				{
					for(i=0;i<document.Form1.hdItemID.length;i++)
						{
//                            objUserAction = eval('document.Form1.hdAction' + i);
//                            objStatus = eval('document.Form1.hdStatus' + i);

//						    if(jAction > 0 && objStatus.value != 50 && allTrim(objUserAction.value) != 'SKIP')
//						        {				                    
				                    if(getNumeric(document.Form1.txtQty[i].value) <= 0)
				                        {
                                        <% if Trim(dtEDIHdr.Rows(0)("EDIProfileID")) <> "DEL0000001" Then %>
                                            alert("Please specify Order Quantity!")
                                            document.Form1.txtQty[i].focus();
                                            return false;
                                        <%End If %>    
				                        }				                    
//						        }
							jItemDtlStr += ((IsBlank(jItemDtlStr)) ? '' : '|~!') 
					            + document.Form1.hdEDIDtlRowID[i].value 					            
					            + jFldSep + document.Form1.txtItemNo[i].value 
					            + jFldSep + document.Form1.hdItemID[i].value 					            
					            + jFldSep + document.Form1.txtQty[i].value
					            + jFldSep + document.Form1.txtPrice[i].value
                                + jFldSep + document.Form1.txtContainer[i].value
                                + jFldSep + document.Form1.txtBuyerPONo[i].value
                                + jFldSep + document.Form1.cboContType[i].options[document.Form1.cboContType[i].selectedIndex].value
                                ;
					         }
				}
				
            document.Form1.hdSaveItemDtl.value = jItemDtlStr;
			return true;
		}	

        function SaveInvPack(jAction)
		{
			var i, jFldSep='!~|', jItemDtlStr='';
            debugger;
			if(document.Form1.txtInvPackContainer == null) return true;
			
			if(document.Form1.hdInvPackID.length == null)
				{				   
					jItemDtlStr = document.Form1.hdInvPackID.value 
			            + jFldSep + document.Form1.txtInvPackContainer.value;
				}
			else
				{
					for(i=0;i<document.Form1.hdInvPackID.length;i++)
					{                            
						jItemDtlStr += ((IsBlank(jItemDtlStr)) ? '' : '|~!') 
					            + document.Form1.hdInvPackID[i].value
					            + jFldSep + document.Form1.txtInvPackContainer[i].value;					            
					}
				}
				
            document.Form1.hdSaveInvPack.value = jItemDtlStr;
			return true;
		}	

		//========================= Form Level Functions ==================================              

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
//			                objItemDs = document.Form1.txtItemDescr;
//			                objIsColor = document.Form1.hdIsColor;
			            }
			        else
			            {
			                objItemID = document.Form1.hdItemID[jIdx];
			                objItemNo = document.Form1.txtItemNo[jIdx];
			                objItemNo2 = document.Form1.txtItemNo2[jIdx];
//			                objItemDs = document.Form1.txtItemDescr[jIdx];
//			                objIsColor = document.Form1.hdIsColor[jIdx];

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
                    case 'INV':       //  Invoice Entry Page
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Shipping/InvoiceEntry.aspx?OptionID=301031000&pRowID="+ jRowID +"&Mode=2&Param=");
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
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' style="height:26">
					<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;EDI DSR</a></td>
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
						<input type="submit" name="btnProcess" id="btnProcess" value="Insert Vessel Details" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 160px; HEIGHT: 20px" tabindex='72'/>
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

		        <!----------- Vendor, EDI File, & Imported On ----------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="middle">
                    &nbsp;<a class="AncHomePage" href="javascript:CallForm('ASSO','02')">Vendor</a>&nbsp;
                    </td>
					<td width="38%" class="BorderRight BorderBottom questions">
					    <%
					        Response.Write("<input type='text' id='txtVendor' name='txtVendor' maxlength='100' value='" & Replace(dtEDIHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:75%;' />")
					        If dtInvHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtInvHdr.Rows(0).Item("VendorName")) & "&nbsp;</span>")
					        End If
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

		        <!----------- Inv No, Master BL, & Contrainer ----------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">
					    &nbsp;Invoice No.&nbsp;
					</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input type='text' id='txtInvNo' name='txtInvNo' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Trim(dtEDIHdr.Rows(0).Item("InvNo")) & "' style='width: 100%' TabIndex='2' />")
					        If Trim(dtEDIHdr.Rows(0).Item("Master_InvNo")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("Master_InvNo") & "&nbsp;</span>")
					        If dtInvHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtInvHdr.Rows(0).Item("InvNo")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Master BL&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
						<%
                            Response.Write("<input type='text' id='txtMBL' name='txtMBL' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Trim(dtEDIHdr.Rows(0).Item("MBL")) & "' style='width: 100%' TabIndex='2' />")
						    If Trim(dtEDIHdr.Rows(0).Item("Master_MBL")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("Master_MBL") & "&nbsp;</span>")
					        If dtInvHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtInvHdr.Rows(0).Item("MBL")) & "&nbsp;</span>")
					        End If
                        %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="Top">
					    &nbsp;Container&nbsp;
					</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
						<%
						    'If Trim(dtEDIHdr.Rows(0).Item("EDIProfileID")) <> "DEL0000019" Then ' Not for Cost Plus
						    Response.Write("<div style='display:" & IIf(Trim(dtEDIHdr.Rows(0).Item("EDIProfileID")) = "DEL0000019", "none", "") & "'>")
						    Response.Write("<input type='text' id='txtContainerHdr' name='txtContainerHdr' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Trim(dtEDIHdr.Rows(0).Item("Container")) & "' style='width: 100%' TabIndex='2' />")
						    If Trim(dtEDIHdr.Rows(0).Item("Master_Container")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("Master_Container") & "&nbsp;</span>")
						    'If dtPOHdr.Rows.Count > 0 Then
						    '    Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("Container")) & "&nbsp;</span>")
						    'End If
						    Response.Write("</div>")
						    'End If
                        %>
					&nbsp;</td>
				</tr>

		        <!----------- Vessel Name, ETD, ETA --------------------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">&nbsp;Vessel Name&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
						<%
					        Response.Write("<input type='text' id='txtVesselName' name='txtVesselName' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Trim(dtEDIHdr.Rows(0).Item("VesselName")) & "' style='width: 100%' TabIndex='2' />")
					        If Trim(dtEDIHdr.Rows(0).Item("Master_VesselName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("Master_VesselName") & "&nbsp;</span>")
					        If dtInvHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtInvHdr.Rows(0).Item("VesselName")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;ETD&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
						<%
						    Response.Write(FrontObject.GetC1DateTextHTML("txtETD", "hdETD", CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ETD")), , intMode > 0))
						    If Trim(dtEDIHdr.Rows(0).Item("Master_ETD")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("Master_ETD"), intDtFormat, True, True) & "&nbsp;</span>")
						    If dtInvHdr.Rows.Count > 0 Then
						        Response.Write("<br /><span class='Green'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ETD"), intDtFormat, True, True) & "&nbsp;</span>")
						    End If
						%>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="Top">&nbsp;ETA&nbsp;</td> 
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
						<%
						    Response.Write(FrontObject.GetC1DateTextHTML("txtETA", "hdETA", CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ETA")), , intMode > 0))
						    If Trim(dtEDIHdr.Rows(0).Item("Master_ETA")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("Master_ETA"), intDtFormat, True, True) & "&nbsp;</span>")
						    If dtInvHdr.Rows.Count > 0 Then
						        Response.Write("<br /><span class='Green'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ETA"), intDtFormat, True, True) & "&nbsp;</span>")
						    End If
						%>
					&nbsp;</td>
				</tr>
		        <!----------- AWB No., AWB Date, & Existing PO ID ------------------------------------->
				<tr style="height: 22px">
					<td width="2%" nowrap class="BorderLeft BorderRight BorderBottom questions" valign="top">&nbsp;AWB No.&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input type='text' id='txtAWBNo' name='txtAWBNo' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Trim(dtEDIHdr.Rows(0).Item("AWBNo")) & "' style='width: 100%' TabIndex='2' />")
					        If Trim(dtEDIHdr.Rows(0).Item("Master_AWBNo")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("Master_AWBNo") & "&nbsp;</span>")
					        If dtInvHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtInvHdr.Rows(0).Item("AWBNo")) & "&nbsp;</span>")
					        End If
					    %>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;AWB Date&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write(FrontObject.GetC1DateTextHTML("txtAWBDt", "hdAWBDt", CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("AWBDate")),intDtFormat , intMode > 0))
					        If Not IsDBNull( dtEDIHdr.Rows(0).Item("Master_AWBDate"))Then
					            If Trim(dtEDIHdr.Rows(0).Item("Master_AWBDate")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("Master_AWBDate"), intDtFormat, True, True) & "&nbsp;</span>")
					        End If 
					        If dtInvHdr.Rows.Count > 0 Then
					            Response.Write("<br /><span class='Green'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("AWBDate"), intDtFormat, True, True) & "&nbsp;</span>")
					        End If
						%>
					&nbsp;</td>
					<td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Existing Invoice&nbsp;</td>
					<td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">
					    <%
					        Response.Write("<input id='hdBuyerPOID' name='hdBuyerPOID' type='hidden' value='" & Trim(dtEDIHdr.Rows(0).Item("InvID")) & "' />")
					        Response.Write("<input type='text' id='txtBuyerPOID2' name='txtBuyerPOID2' value='' readonly style='width:0px;height:0px' onfocus='javascript:BuyerPOSelected()' />")
					        If dtInvHdr.Rows.Count > 0 Then
					            'strValue = IIf(dtPOHdr.Rows(0).Item("Status") = "65", "Closed", IIf(dtPOHdr.Rows(0).Item("Status") = "50", "Cancel", IIf(dtPOHdr.Rows(0).Item("Status") = "20", "On Hold", "")))
					            Response.Write("&nbsp;<a class='Green' href='javascript:CallForm(" & Chr(34) & "INV" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("InvID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")'>")
					            Response.Write("" & FrontObject.removeZeros(dtEDIHdr.Rows(0).Item("InvID"), 3) & "</a>")
					            'Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & strValue & "</sup></span>")
					        Else
					            Response.Write("&nbsp;<span class='ErrorMessage Bold'>Not Mapped</span>")
					            'If intMode > 0 And blnLinkAnyPO And Trim(dtEDIHdr.Rows(0).Item("CustomerID")) <> "" And Trim(dtEDIHdr.Rows(0).Item("VendorID")) <> "" Then Response.Write("<br />&nbsp;<a class='questions' href='javascript:OpenHelp(" & Chr(34) & "POHELP" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'>Link to an existing PO</a>")
					        End If
					        'If Trim(dtEDIHdr.Rows(0).Item("NewPOID")) <> "" Then
					        '    Response.Write("<br />&nbsp;<span class='questions'>Saved to:</span>")
					        '    Response.Write("&nbsp;<a class='ErrorMessage Bold' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("NewPOID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")'>")
					        '    Response.Write("" & FrontObject.removeZeros(dtEDIHdr.Rows(0).Item("NewPOID"), 3) & "</a>")
					        'End If
                        %>
					</td>
				</tr>
                <%If Trim(dtEDIHdr.Rows(0).Item("EDIProfileID")) = "DEL0000020" Then%>
                <tr style='height:22px;'>
                    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;Container Type&nbsp;</td>
                    <td width="18%" nowrap class="BorderRight BorderBottom questions" valign="top">                        
                        <%                   
                            Response.Write(FrontObject.BuildHTMLCombo(dtContainerType, "cboContainerType", Trim(dtEDIHdr.Rows(0).Item("ContainerTypeID")), "", iComboCount))
                            If Trim(dtEDIHdr.Rows(0).Item("Master_ContainerType")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("Master_ContainerType")) & "&nbsp;</span>")
                        %>
                        &nbsp;
                    </td> 
                    <td nowrap width="2%" class="BorderRight BorderBottom questions" valign="top">&nbsp;&nbsp;</td>
                    <td width="18%" colspan="3" nowrap class="BorderRight BorderBottom questions" valign="top">
                    
                    </td>
                </tr>
                <%End If %>

                
			</table>
			<!--===============================================================================================-->


			<!--========== Item Details =======================================================================-->
			    <%
			        DiplayItemGrid()
			    %>
			<!--===============================================================================================-->

			<!--========== Packing Details ====================================================================-->
			    <%
			        'DisplayPacking()
			        DisplayPackDetails()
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
						    'Response.Write("<textarea id='txtPORemarks' name='txtPORemarks' TabIndex='89' rows='5' class='inputNoBorder questions' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' >" & Replace(IIf(Trim(dtEDIHdr.Rows(0).Item("PORemarks")) <> "", Trim(dtEDIHdr.Rows(0).Item("PORemarks")), dtEDIHdr.Rows(0).Item("MasterPORemarks")), "'", "&#039;") & "</textarea>")
                        %>					
					</td>
				</tr>
			    <%
			        'If Trim(dtEDIHdr.Rows(0).Item("PORemarks")) <> "" Then
			        '    Response.Write("<tr><td colspan='6' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
			        '    Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PORemarks")) & "&nbsp;</span></td>")
			        '    Response.Write("</tr>")
			        'End If
			        'If dtPOHdr.Rows.Count > 0 Then
			        '    If Trim(dtPOHdr.Rows(0).Item("PORemarks")) <> "" Then
			        '        Response.Write("<tr><td colspan='6' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
			        '        Response.Write("<span class='Green'>&nbsp;" & Trim(dtPOHdr.Rows(0).Item("PORemarks")) & "&nbsp;</span></td>")
			        '        Response.Write("</tr>")
			        '    End If
			        'End If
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
            <input type="hidden" name="hdSaveInvPack" id="hdSaveInvPack" />
            <input type="hidden" id="hdInvoicePackDetails_Save" name="hdInvoicePackDetails_Save" />
		    <!-- ----------------------------------------------------------------------- -->

             <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>

        </form>
	</body>
</html>
