<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SREDIEntry" CodeFile="SREDIEntry.aspx.vb"  validateRequest="false" EnableEventValidation="false" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSrEdientry" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
<script type="text/javascript" language="javascript">
		

		//========================= Save Validations ======================================
        function callSubmit()
            {
                <% If intMode <= 0 Then Response.Write("return true;" & vbNewLine) %>

                if(document.Form1.cboMR != null) document.Form1.cboMR.disabled = false;
                if(document.Form1.cboTeam != null) document.Form1.cboTeam.disabled = false;
                if(document.Form1.cboQR != null) document.Form1.cboQR.disabled = false;
                if(document.Form1.cboLR != null) document.Form1.cboLR.disabled = false;
                if(document.Form1.cboQPA != null) document.Form1.cboQPA.disabled = false;
                if(document.Form1.cboDept != null) document.Form1.cboDept.disabled = false;
                if(document.Form1.cboBuyer != null) document.Form1.cboBuyer.disabled = false;
                if(document.Form1.cboSeason != null) document.Form1.cboSeason.disabled = false;
                if(document.Form1.cboCurrency != null) document.Form1.cboCurrency.disabled = false;
                if(document.Form1.cboPriceTerm != null) document.Form1.cboPriceTerm.disabled = false;

                if(!ValidatePictureAction()) return false;
                return true;            
            }
        
		//========================= Form Level Functions ==================================

		//========================= Picture Level Functions ===============================
		function SetPictureAction(jIdx, sFld)
			{
			    var jValue=0, rdObj, hdObj, rdIDObj, hdIDObj, spnObj;
			    rdObj = eval('document.Form1.rd'+sFld+'Action');
			    hdObj = eval('document.Form1.hd'+sFld+'Action');
			    rdIDObj = eval('document.Form1.rd'+sFld+'ID');
			    hdIDObj = eval('document.Form1.hd'+sFld+'ID');
			    spnObj = eval('document.all.spn'+sFld+'Action');
                if(rdObj == null || rdObj.length == null) return;
                rdObj[jIdx].checked = true;
                jValue = getInteger(rdObj[jIdx].value);
                hdObj.value = jValue;
                
			    SetDisplayStyle(spnObj, jValue>0);
			    
			    if(jValue <= 0) {
			            if(hdIDObj != null) hdIDObj.value = '';
			            if(rdIDObj != null) {
			                    if(rdIDObj.length != null) {
			                            for(i=0;i<rdIDObj.length;i++) rdIDObj[i].checked = false;
			                        }
			                    else rdIDObj.checked = false;
			                }
			        }
			}
		function SetPictureUpdateAction(jIdx, sFld)
		    {
			    var jValue='', rdIDObj, hdIDObj;
			    rdIDObj = eval('document.Form1.rd'+sFld+'ID');
			    hdIDObj = eval('document.Form1.hd'+sFld+'ID');
                if(rdIDObj == null) return;
                if(rdIDObj.length != null) rdIDObj = rdIDObj[jIdx];
                rdIDObj.checked = true;
                jValue = allTrim(rdIDObj.value);
                hdIDObj.value = jValue;
		        
		        // ------ Check Exclusivity ------------------------
		        CheckUpdateAction(jIdx, sFld, 2);
		        CheckUpdateAction(jIdx, sFld, 3);
		        // -------------------------------------------------
		    }
		function CheckUpdateAction(jIdx, sFld, oFld)
			{
			    var sFld2 = 'ProductPicture' + oFld;
		        if(sFld.indexOf(oFld) > 0) sFld2 = 'ProductPicture';
		        
			    var hdObj, hdObj2, rdIDObj, hdIDObj, rdIDObj2, hdIDObj2;
			    hdObj = eval('document.Form1.hd'+sFld+'Action');
			    hdObj2 = eval('document.Form1.hd'+sFld2+'Action');
		        if(hdObj == null || hdObj2 == null || getInteger(hdObj2.value) < 1) return;

			    rdIDObj = eval('document.Form1.rd'+sFld+'ID');
			    hdIDObj = eval('document.Form1.hd'+sFld+'ID');
			    rdIDObj2 = eval('document.Form1.rd'+sFld2+'ID');
			    hdIDObj2 = eval('document.Form1.hd'+sFld2+'ID');
		        
		        if(rdIDObj2.length == null) rdIDObj2.checked = false;
		            else rdIDObj2[jIdx].checked = false;
		        if(allTrim(hdIDObj2.value) == allTrim(hdIDObj.value)) hdIDObj2.value = '';
		    }
		function ValidatePictureAction()
			{
                <% If wzSRMapping.ActiveStepIndex <> 5 Then Response.Write("return true;" & vbNewLine) %>
			    return true;
			}

		//========================= Comment Level Functions ===============================
		function SetCommentAction(jIdx)
			{
			    var jValue=0;
                if(document.Form1.rdCommentAction == null || document.Form1.rdCommentAction.length == null) return;
                document.Form1.rdCommentAction[jIdx].checked = true;
                jValue = getInteger(document.Form1.rdCommentAction[jIdx].value);
                document.Form1.hdCommentAction.value = jValue;
                
                if(document.Form1.taComments != null)
                    document.Form1.taComments.style.display = ( (jValue < 0) ? 'none' : '');

			    SetDisplayStyle(document.Form1.rdSRCriticalRowID, jValue>0);
			    SetDisplayStyle(document.all.spnSRCriticalRowID, jValue<=0);
			    if(jValue > 0) SetRadioValueEx(document.Form1.rdSRCriticalRowID, document.Form1.hdSRCriticalRowID, 0);
			}

		//========================= Team Level Functions ==================================
        function MRSelected()
            {
                <% If intMode <= 0 Or Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) <> "" Then Response.Write("return;" & vbNewLine) %>

                var jReturnValue='';
                jReturnValue = SREDIEntry.GetComboValue('99', document.Form1.cboMR.value, '', '', '');

                if(jReturnValue != null);
                    {
                        FillComboString(document.Form1.cboTeam, jReturnValue.value, document.Form1.hdTeamID.value);
                        document.Form1.cboTeam.disabled = document.Form1.cboTeam.length < 2;
                        TeamSelected();
                    }
            }

        function TeamSelected()
            {
                <% If intMode <= 0 Or Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) <> "" Then Response.Write("return;" & vbNewLine) %>

                LoadSubTeam(document.Form1.cboQR, document.Form1.cboTeam.value, '03', document.Form1.hdQRID)
                LoadSubTeam(document.Form1.cboLR, document.Form1.cboTeam.value, '02', document.Form1.hdLRID)
                LoadSubTeam(document.Form1.cboQPA, document.Form1.cboTeam.value, '04', document.Form1.hdQPAID)
            }

        function LoadSubTeam(cboObj, TeamID, TeamType, hdObj)
            {
                var jReturnValue='';
                jReturnValue = SREDIEntry.GetComboValue(TeamType, TeamID, '', '', '[Not Selected]');
                if(jReturnValue == null) return;

                FillComboString(cboObj, jReturnValue.value, hdObj.value);
                cboObj.disabled = cboObj.length < 2;
            }


		//========================= Item Level Functions ==================================
        function ItemSelected()
            {
   
               if (IsBlank(document.Form1.hdItemRef2.value)) return;
          
              // document.Form1.hdItemRef.value = document.Form1.hdItemRef2.value;
               document.Form1.hdItemRef2.value = '';
               
               strItemDs = document.Form1.hdItemID.value;
               arrIDs = strItemDs.split('|');
               document.Form1.hdItemID.value = arrIDs[0];
               LoadItemDetails(0);
            } 

        function LoadItemDetails(jCalledFrom)
            {
                var jItemString="", jItemRef, arrItem;
                if(jCalledFrom > 0) jItemRef = document.Form1.hdItemRef.value;
                    else jItemRef = document.Form1.hdItemID.value;
                jItemString = SREDIEntry.GetItemDetails( jItemRef, jCalledFrom).value;
                
                arrItem = jItemString.split('|');
                document.Form1.hdItemID.value = arrItem[0];
                document.Form1.hdItemRef.value = ( (arrItem.length) > 1 ? arrItem[1] : '');
                document.Form1.hdItemDs.value = ( (arrItem.length) > 2 ? arrItem[2] : '');

                if(!IsBlank(jItemString) && arrItem.length > 2 && !IsBlank(arrItem[2]))
                        document.all.spnItemDescr.innerHTML = allTrim(arrItem[2]);
                    else document.all.spnItemDescr.innerHTML = "<span class='ErrorMessage Bold'>Invalid Item Reference</span>";
                   
            } 

        function ProductSelected2AddItem()
            {
                if(IsBlank(document.Form1.txtProdDescr.value)) return;

                var strProdID='', strParam='', strReturnField='';

                strProdID = document.Form1.hdProdID.value; 
                document.Form1.txtProdDescr.value = '';
                document.Form1.hdProdID.value = '';

                strParam = document.Form1.hdClientItemCode.value + '!~|' + strTrans(document.Form1.hdClientItemDescr.value,'&','$!');
                strReturnField = 'document.Form1.hdItemID' + '!~|' + 'document.Form1.hdItemRef2'


                if(IsBlank(strProdID) || IsBlank(strParam)) return;
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=&Mode=1&ProdID="+strProdID+"&Param="+strParam+"&ReturnField="+strReturnField+"","_blank","toolbar=no, status=yes, scrollbars");
            }

		 function BaseMaterialSelected()
            {
                if(document.Form1.txtBaseMaterial2 == null || IsBlank(document.Form1.txtBaseMaterial2.value)) return;

                var ItemID, arrItem;
			    document.Form1.txtBaseMaterial.value = document.Form1.txtBaseMaterial2.value;
			    document.Form1.txtBaseMaterial2.value='';

			    ItemID = document.Form1.hdBaseMaterialID.value;
			    arrItem = ItemID.split("|");
			    document.Form1.hdBaseMaterialID.value = allTrim(arrItem[0]);
			    
            }

		//========================= Open Masters / Help ===================================
        function OpenHelp(jHelpID, jIDFld, jDsFld, AddonInfo, AddonInfo2)
            {
            switch (jHelpID)
                {
                case 'ITHELP':
				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/MadeUpHelpList.aspx?HelpNo=70&IdField="+jIDFld+"&TextField="+jDsFld+"&TextAlso=T&FieldIndex=-1&LoadAll=1");
                        break;
                case 'MMH':
        				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/MaterialMaster/MaterialNavDtl.aspx?OptionID=301068000&IdField="+jIDFld+"&TextField="+jDsFld+"&ItemTypeID="+AddonInfo+"&ItemCatgID="+AddonInfo2+"&intmode=2&NAVMode=1");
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

    	function OpenHelpIdx(jHelpID, jIdx, jObj, jIDFld, jDsFld, AddonInfo, AddonInfo2)
			{
			    if(jObj == null) return;
			    if(jObj.length != null) {
			                jIDFld += '['+jIdx+']';
			                jDsFld += '['+jIdx+']';
			            }
		        OpenHelp(jHelpID, jIDFld, jDsFld, AddonInfo, AddonInfo2);
            }  


    	function CallForm(jGenID,jRowID, jType, jType2, jType3)
			{
				switch (jGenID) {
				    case 'CUS' :     // Customer
				            if(IsBlank(jRowID)) return;
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'ASSO' :     // Associate Master
    		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID="+jRowID+"&AssoType="+jRowID+"&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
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
            		case 'SRE':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplEntry.aspx?OptionId=301006000&Mode=&pRowID="+jRowID+"&Param=");
            				break;	           	
				    case 'MM' :     // Material Master
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/MaterialMaster/MaterialNavDtl.aspx?OptionID=301068000&ItemTypeID="+jRowID+"&intmode=2");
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
				// Refresh Parent
				<%
				    If wzSRMapping.ActiveStepIndex = 2 Then
				        Response.Write("if(document.Form1.cboTeam != null && IsBlank(document.Form1.cboTeam.value))" & vbNewLine)
				        Response.Write("MRSelected();" & vbNewLine)
				    End If
				%>
				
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
		<form id="Form1" method="post" runat="server" onsubmit="return callSubmit()">
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' style="height:26">
					<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;EDI <%=strSRCaption%></a></td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
					</td>
				</tr>
			<!--===============================================================================================-->


			<%
			    DisplayEDIDetails()
			    DisplayCustomerVendorView()
			    DisplayItemView()
			    DisplayTeamView()
			%>
			    <%If lblErrorMsg.Visible Then%>
				<tr><td align="left" colspan="6">
		            <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red" Width="100%"></asp:label>
				</td></tr>
				<%End If%>
			</table>
			<asp:Wizard ID="wzSRMapping" runat="server" Width="100%"
			    StartNextButtonText="Save Mapping and Go to Next Step" 
			    StepNextButtonText="Save Mapping and Go to Next Step" 
			    StepPreviousButtonText="Save Mapping and Go to Previous Step" 
			    FinishCompleteButtonText="Save Sample Request" 
			    FinishPreviousButtonText="Save Mapping and Go to Previous Step" 
			    NavigationButtonStyle-CssClass="InputButtonBorder XXSmall"
			    DisplaySideBar="false" SideBarStyle-CssClass="yellow" SideBarStyle-VerticalAlign="Top"
			    SideBarStyle-BorderStyle="Outset" SideBarStyle-BorderWidth="1px"  SideBarStyle-Width="100px"
			    SideBarButtonStyle-CssClass="AncHomePageNormal" SideBarButtonStyle-Font-Underline="false"
			    HeaderStyle-CssClass = "silver questions Bold SmallCaps" HeaderStyle-Height = "20"
			    BorderStyle="None" BorderWidth="0px">
                <WizardSteps>
                     <asp:WizardStep runat="server" Title="Customer" ID="wsCustomer" StepType="Start">
			            <%
			                DisplayCustomerVendorDetails()
			            %>
                     </asp:WizardStep>
                     <asp:WizardStep runat="server" Title="Item" ID="wsItem" StepType="Step">
                        <%
                            DisplayItemDetails()
                        %>
                     </asp:WizardStep>
                     <asp:WizardStep runat="server" Title="Team" ID="wsTeam" StepType="Step">
                        <%
                            DisplayTeamDetails()
                        %>
                     </asp:WizardStep>
                     <asp:WizardStep runat="server" Title="Price" ID="wsPrices" StepType="Step">
                        <%
                            DisplayPriceDetails()
                        %>
                     </asp:WizardStep>
                     <asp:WizardStep runat="server" Title="Colors" ID="wsColors" StepType="Step">
                        <%
                            DisplayColorDetails()
                        %>
                     </asp:WizardStep>
                     <asp:WizardStep runat="server" Title="Pictures" ID="wsImages" StepType="Step">
                        <%
                            DisplayProductPictures()
                        %>
                     </asp:WizardStep>
                     <asp:WizardStep runat="server" Title="Logistic" ID="wsLogistic" StepType="Step">
                        <%
                            DisplayLogisticDetails()
                        %>
                     </asp:WizardStep>
                     <asp:WizardStep runat="server" Title="Comments" ID="wsComments" StepType="Step">
                        <%
                            DisplayCommentDetails()
                        %>
                     </asp:WizardStep>
                     <asp:WizardStep runat="server" Title="Finish" ID="wsFinish" StepType="Finish">
                        <%
                            DisplayFinishDetails()
                        %>
                     </asp:WizardStep>
                </WizardSteps>
            </asp:Wizard>
			<%
			    ' ========== Footer =======================================================================
			    Response.Write("<table cellpadding='0' cellspacing='0' width='100%' border='0'>")
			    '' Response.Write("<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>")
			    Response.Write("<tr>")
			    Response.Write("<td class='BorderPageBottom silver XXSmall Italic' style='height:20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
			    Response.Write("<td class='BorderPageBottom silver XXSmall Italic' align='right'>")
			    Response.Write("All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font> ")
			    Response.Write("</td>")
			    Response.Write("</tr>")
			    Response.Write("</table>")
			    Response.Write("<input type='hidden' name='hdSaveItemDtl' id='hdSaveItemDtl' />")
			    ' =========================================================================================
			%>
		    

        </form>
	</body>
</html>
