<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POAdvanceNav" CodeFile="POAdvanceNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head runat="server" >
    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
</head>
		<body onload="pload()" style="margin: 0 0 0 0">
        <div runat="server" >
        <script type="text/javascript" language="javascript">
    // ==== Transfer Teams ============================================
        function CheckRelation(jIdx)
            {
                var strTeamString = '00000000';
                var jTeamID='', jMRID='', jLRID='', jQRID='', jQPAID='', jCustomerID='', jVendorID='', jDeptID='', jMerchID='', jPOTypeID=0;
                if(document.Form1.hdTeamID1 != null && document.Form1.hdTeamID1.length != null) jTeamID = document.Form1.hdTeamID1[jIdx].value;
                if(document.Form1.hdMRTeamID1 != null && document.Form1.hdMRTeamID1.length != null) jMRID = document.Form1.hdMRTeamID1[jIdx].value;
                if(document.Form1.hdLRTeamID1 != null && document.Form1.hdLRTeamID1.length != null) jLRID = document.Form1.hdLRTeamID1[jIdx].value;
                if(document.Form1.hdQRTeamID1 != null && document.Form1.hdQRTeamID1.length != null) jQRID = document.Form1.hdQRTeamID1[jIdx].value;
                if(document.Form1.hdQPATeamID1 != null && document.Form1.hdQPATeamID1.length != null) jQPAID = document.Form1.hdQPATeamID1[jIdx].value;
                if(document.Form1.hdCustomerID != null && document.Form1.hdCustomerID.length != null) jCustomerID = document.Form1.hdCustomerID[jIdx].value;
                if(document.Form1.hdVendorID1 != null && document.Form1.hdVendorID1.length != null) jVendorID = document.Form1.hdVendorID1[jIdx].value;
                if(document.Form1.hdCustomerDeptID1 != null && document.Form1.hdCustomerDeptID1.length != null) jDeptID = document.Form1.hdCustomerDeptID1[jIdx].value;
                if(document.Form1.hdVendMerchID1 != null && document.Form1.hdVendMerchID1.length != null) jMerchID = document.Form1.hdVendMerchID1[jIdx].value;
                if(document.Form1.hdPOTypeID != null && document.Form1.hdPOTypeID.length != null) jPOTypeID = document.Form1.hdPOTypeID[jIdx].value;
                
                strTeamString = PONav.CheckTeamRelation(jTeamID, jMRID, jLRID, jQRID, jQPAID, jCustomerID, jVendorID, jDeptID, jMerchID, jPOTypeID).value;
                
                if(document.Form1.txtMRTeamDescr != null && document.Form1.txtMRTeamDescr.length != null) document.Form1.txtMRTeamDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(0,1)) == 0) ? "" : "red");
                if(document.Form1.txtLRTeamDescr != null && document.Form1.txtLRTeamDescr.length != null) document.Form1.txtLRTeamDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(1,1)) == 0) ? "" : "red");
                if(document.Form1.txtQRTeamDescr != null && document.Form1.txtQRTeamDescr.length != null) document.Form1.txtQRTeamDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(2,1)) == 0) ? "" : "red");
                if(document.Form1.txtQPATeamDescr != null && document.Form1.txtQPATeamDescr.length != null) document.Form1.txtQPATeamDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(3,1)) == 0) ? "" : "red");
                if(document.Form1.txtCustomerDescr != null && document.Form1.txtCustomerDescr.length != null) document.Form1.txtCustomerDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(4,1)) == 0) ? "" : "red");
                if(document.Form1.txtVendorDescr != null && document.Form1.txtVendorDescr.length != null) document.Form1.txtVendorDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(5,1)) == 0) ? "" : "red");
                if(document.Form1.txtCustomerDeptDescr != null && document.Form1.txtCustomerDeptDescr.length != null) document.Form1.txtCustomerDeptDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(6,1)) == 0) ? "" : "red");
                if(document.Form1.txtVendMerchDescr != null && document.Form1.txtVendMerchDescr.length != null) document.Form1.txtVendMerchDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(7,1)) == 0) ? "" : "red");
            }
       
        function SetALLTeamDescr()
            {
                var i, jID='', arr, blnDirty = false;
                if( IsBlank(document.Form1.txtTeamDescr1[0].value) ) return;
                
                jID = document.Form1.hdTeamID1[0].value;
                document.Form1.hdTeamID1[0].value = '';
                document.Form1.txtTeamDescr1[0].value = '';
                
                arr = jID.split('|');
                if(arr.length < 3) return;

                for(i=1; i < document.Form1.txtTeamDescr1.length; i++)
                    {
                        if( getInteger(document.Form1.hdPOTeamMode[i].value) < 1) continue;

                        blnDirty = (document.Form1.hdTeamID1[i].value != arr[0]);

                        document.Form1.hdTeamID1[i].value = arr[0];
                        document.Form1.txtTeamDescr[i].value = arr[1];
                        document.Form1.txtCoordinator[i].value = arr[2];
                        document.Form1.txtTeamDescr[i].style.fontWeight = ( (document.Form1.hdTeamID[i].value == arr[0]) ? "normal" : "Bold");

                        if(blnDirty) CheckRelation(i);
                    }
            }
            
        function SetALLSubTeamDescr(txtOld, txtNew, hdOld, hdNew, hdUsage)
            {
                if(txtNew == null) return;
                if( IsBlank(txtNew[0].value) ) return;

                var i, blnDirty = false;

                for(i=1; i < txtNew.length; i++)
                    {
                        if( getInteger(document.Form1.hdPOTeamMode[i].value) < 1)  continue;
                        if(hdUsage != null)
                            {
                                if( getInteger(hdUsage[i].value) > 0 ) continue;
                            }

                        blnDirty = (hdNew[i].value != hdNew[0].value);
                        txtOld[i].value = txtNew[0].value;
                        hdNew[i].value = hdNew[0].value;
                        txtOld[i].style.fontWeight = ( (hdNew[i].value == hdOld[i].value) ? "normal" : "bold");

                        if(blnDirty) CheckRelation(i);
                    }

                txtNew[0].value = '';
                hdNew[0].value = '';
            }
            
        function SetTeamDescr(jIdx)
            {
                var jID='', arr, blnDirty = false;
                if( IsBlank(document.Form1.txtTeamDescr1[jIdx].value) ) return;
                document.Form1.txtTeamDescr1[jIdx].value = '';
                
                jID = document.Form1.hdTeamID1[jIdx].value;
                arr = jID.split('|');
                if(arr.length < 3) return;

                if(document.Form1.hdTeamID1[jIdx].value != arr[0]) blnDirty = true;
                document.Form1.hdTeamID1[jIdx].value = arr[0];
                document.Form1.txtTeamDescr[jIdx].value = arr[1];
                document.Form1.txtCoordinator[jIdx].value = arr[2];
                document.Form1.txtTeamDescr[jIdx].style.fontWeight = ( (document.Form1.hdTeamID[jIdx].value == arr[0]) ? "normal" : "Bold");
                
                if(blnDirty) CheckRelation(jIdx);
            }
            
        function SetSubTeamDescr(txtOld, txtNew, hdOld, hdNew, jIdx)
            {
                var blnDirty = false;
                if(txtOld == null) return;

                if( IsBlank(txtNew[jIdx].value) ) return;
                
                if(txtOld[jIdx].value != txtNew[jIdx].value) blnDirty = true;
                txtOld[jIdx].value = txtNew[jIdx].value;
                txtNew[jIdx].value = '';
                txtOld[jIdx].style.fontWeight = ( (hdNew[jIdx].value == hdOld[jIdx].value) ? "normal" : "bold");

                if(blnDirty && txtOld[jIdx].name == 'txtVendorDescr')
                    {
                        document.Form1.txtVendMerchDescr[jIdx].value = '';
                        document.Form1.hdVendMerchID1[jIdx].value = '';
                    }
                if(blnDirty) CheckRelation(jIdx);
            }                       
            
		function OpenHelp(HelpNo, txtText, txtID, jIdx)
		    {
		        if(txtText.length != null) 
		            {
		                txtText += '[' + jIdx +']';
		                txtID += '[' + jIdx +']';
		            }

		        var addOnSearch='';
		        switch (HelpNo) {	
					case 10:        // Department
					        addOnSearch = "AssoID='" + document.Form1.hdCustomerID[jIdx].value+"'";
					        break;
					case 231:       // Buyer
					        addOnSearch = "AssoID='" + document.Form1.hdCustomerID[jIdx].value+"' and recenable=1";
					        break;
					case 233:       // Vendor's Contact Person
					        addOnSearch = "AssoID='" + document.Form1.hdVendorID1[jIdx].value+"' and recenable=1";
					        break;
					}
					
			    window.open("../helps/HelpForm.aspx?HelpNo="+HelpNo+"&IdField="+txtID+"&TextField="+txtText+"&TextAlso=T&SearchOn="+addOnSearch,"_blank","toolbars=no, scrollbars, status=yes, width=450, height=360");
		    }
    // ================================================================
    	function CallForm(jGenID, jRowID, jType, jType2, jType3)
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
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType="+jType+"&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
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
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnATranx.aspx?OptionID="+jType+"&POItemRowID="+jRowID+"");
            				break;
            		case 'CAL':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID="+jType+"&POItemRowID="+jRowID+"");
            				break;
            		case 'TNAMAST':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID="+jRowID+"","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'POWIZ':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POWizard.aspx?OptionID="+jType+"&POItemHdrRowID="+jRowID+"","_blank");
            				break;	           	
            		case 'POTnAWIZ':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POTnAWizard.aspx?OptionID="+jType+"&POItemDtlRowID="+jRowID+"","_blank");
            				break;	           	
            		case 'BPO':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId="+jType+"&Mode=&pRowID="+jRowID+"&Param=","_blank");
            				break;	           	
            		case 'POI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID="+jType2+"&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				break;	
            		case 'LIST':
			                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo="+jRowID+"&OptionID="+jType+"&setDefValue=<%=FrontObject.FixURL(Trim(strParamString))%>&SetText=<%=FrontObject.FixURL(Trim(strParamText))%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=") ;
			                break;
                    case 'STAT':
                    		window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/Statistics.aspx"%>?StatisticsID=PO&OptionID=<%=strOptionID%>&LevelID=0&CellData=1&setDefValue=<%=FrontObject.FixURL(Trim(strParamString))%>&SetText=<%=FrontObject.FixURL(Trim(strParamText))%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=") ;
                            break;
            		case 'COM':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=1&MoreParam="+jType3+"&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				break;
                  	case 'WEBLINK':
                          	window.open(jRowID);
            				break;
                    case 'MandEncl':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/MandatoryEnclNav.aspx?OptionID=301015000&ContextID="+jRowID+"&ContextType=51&ContextString="+jType+"&Mode=2&IsMandatory=1&ParentID=0","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
            				break;
                    case 'Encl':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=301015000&ContextID="+jRowID+"&ContextType=51&ContextString="+jType+"&Mode=2&ParentID=0","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }
        function AddActivity()
		    { 
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Po/POActivitypicker.aspx?OptionID=<%=strOptionID%>&RepID=045");   // ,"_blank","toolbars=no, status=yes, scrollbars=yes");
		    }	
		
		function AddPO()
			{
				window.open("POAddSelectPOType.aspx?OptionID=<%=strOptionID%>&POTypes=<%=strPOTypes%>");
                // window.open("POAddEntry.aspx?OptionID=<%=strOptionID%>&intMode=1&pRowID=&POTypes=<%=strPOTypes%>&POType="+jPOType+"");
			}

		function TransferPO(jOptID)
			{
				window.location="PONav.aspx?OptionID="+jOptID+"&POMode=2&POTypes=<%=strPOTypes%>&ParamInfo="+GetValue('hdParam',-1)+"&ParamText="+GetValue('hdParamText',-1)+"";
				//window.open("POTransfer.aspx?OptionID="+jOptID+"&POMode=2");
			}
		
        </script>
        </div>
		<form id="Form1" method="post" runat="server">
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
                        <td colspan='4'>&nbsp;<%=strPOTypesDescr%></td>
					    <td noWrap align="right" colspan='2'>
						    
					    </td>
				    </tr>
				    <tr style="height:24">
					    <td noWrap align='left' colspan='2' width='22%' >
						    &nbsp;<%=IIf(CommonFxn.User.UserPreferences.Item(strPOView) = 0 or intPOMode > 0 , "Search", "")%>
						    <input id="txtSearch" class="InputText" type="text" style="width: 80px;height: 20px" name="txtSearch" runat="server" />
						    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
                            <%
					                sValue = "jsOpenReport(" & Chr(34) & "009POAd" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
					                    & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
					                    & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
					                    & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
					                Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
					                    & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                            %>
                             <input id="btnRefresh" class="InputNoButtonBorder" style="width:0px;height:0px; visibility:hidden;" type="button" value="" name="blnRefresh" runat="server"  />
					    </td>
					    <td noWrap align='left' colspan='2' width='22%' >
					        <%
					            If CommonFxn.User.UserPreferences.Item(strPOView) = 0 Or intPOMode > 0 Then
					                Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
					                Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
					                If intTotalPages > 1 And intSelectedPage > 0 Then
					                    Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
					                End If
					                If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
					                    Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
					                End If
					            End If
					            Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
					            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						    %>  
				            <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
				            <input type='button' runat='server' id='btnView' name='btnView' value='View' style='width: 0px;height: 0px; visibility:hidden' />
					        &nbsp; 
					    </td>
					    <td noWrap align='right' width='22%' >
					        <%If blnApprove And (intPOMode = 2) Then %>
                                <input id='btnSaveTransfer' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Update' name='btnSaveTransfer' runat='server' />
					        <%End If %>
                             &nbsp;
					    </td>
                        <td nowrap align='right' valign='top'>
                         <cc1:C1Menu ID="mnuPOReports" runat="server" Orientation="Horizontal"
                            WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" ClickToOpen="false" CollapseAnimation="Fold" 
                            ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="false"  />
					    </td>
                        <!--td nowrap width='1%' align='right' valign='top'>&nbsp;</td-->
				    </tr>
				  </table>
				  <%FillGrid%>

                  <table cellspacing='0' cellpadding='1' width='100%' border='0'>
				        <% If lblErrorMsg.Visible Then %>	
				        <tr>
					        <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
						        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					        </td>
				        </tr>
				        <%end if%>    
                        <tr>
                            <td nowrap align="left" colspan="3" class='questext2'>
                            <%
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
                                If IsPOApprovalEnabled Then
                                    Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                        & " &nbsp;" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
                                End If
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
                                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")

                                Response.Write("&nbsp;&nbsp;&nbsp;<img alt='No Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />No Comments&nbsp;")
                                Response.Write("&nbsp;<img alt='Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon) & "' />Comments&nbsp;")
                                Response.Write("&nbsp;<img alt='Comments Unread' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />Comments Unread&nbsp;")

                                If intPOMode = 1 Then
                                    Response.Write("&nbsp;&nbsp;&nbsp;")
                                    Response.Write("&nbsp;<img alt='Outstanding' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />&nbsp;Outstanding;&nbsp;")
                                    Response.Write("&nbsp;<img alt='Overdue' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus) & "' />&nbsp;<span class='ErrorMessage Bold'>Overdue;</span>&nbsp;")
                                    Response.Write("&nbsp;<img alt='Completed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Completed;&nbsp;")
                                    Response.Write("&nbsp;<img alt='Delayed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed) & "' />&nbsp;<span class='ErrorMessage'>Delayed;</span>&nbsp;")
                                ElseIf intPOMode = 2 Then
                                    Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<a class='questext' href='javascript:RelationLegend()'>Relation Error</a>&nbsp;")
                                End If
                            %>
				        </td>
                        <td align='right' valign='top' colspan="3">&nbsp;</td>
                    </tr>
                 </table>
                 
                  <%--<cc2:C1GridView ID ="gvItemDetail" Width ="100%" VisualStyle="ArcticFox" AllowColMoving = true
				    UseEmbeddedVisualStyles=true AutoGenerateColumns=true runat ="server" PageSize=50  
                    ScrollSettings-ScrollMode=ScrollBar ScrollSettings-ScrollOrientation=Both AllowPaging=true
                    PagerSettings-Mode=Numeric  PagerSettings-Position =TopAndBottom  PagerStyle-HorizontalAlign=Center>
                   </cc2:C1GridView>--%>
				 
			    <!---------------------------------------------------------->
			    <input type='hidden' id = 'hdDtlID'  name='hdDtlID'/>
			    <input type='text' name = 'hdDtl' id = 'hdDtl' style='WIDTH: 0px; HEIGHT: 0px'/>
			    <input type='hidden' id = 'hdStyleID' name='hdStyleID' />
                <%
                    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
                    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
                %>

                <input type='submit' id='btnBulkUpdate' name='btnBulkUpdate' runat='server' style='width: 0px; height: 0px; visibility:hidden' value='' />
			    <input type="hidden" id="hdBulkUpdateAddParam" name="hdBulkUpdateAddParam" value="" />
			    <input type="hidden" id="hdBulkActionParameter" name="hdBulkActionParameter" value="" />
                <input type="hidden" id="hdBulkActionType" name="hdBulkActionType" value="" />

                <input type='button' id='btnMoveTnA_OnHelpSelction' name='btnMoveTnA_OnHelpSelction' onclick='MoveToTnA()' value='Move' style='WIDTH: 0px; HEIGHT: 0px; visibility:hidden' />
                <input type='hidden' id='hdMoveTnA_SelectedValue' name='hdMoveTnA_SelectedValue' value='' />
			    <!-- ----------------------------------------------------------------------- -->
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
