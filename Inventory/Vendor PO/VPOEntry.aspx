<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VPOEntry" CodeFile="VPOEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pLoad()" style="margin: 0 0 0 0">
    <div runat ="server" >
    
     <script type="text/javascript" language="javascript">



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
         function ActivitySelected()
            {    if (IsBlank(document.Form1.hdActivityDtl.value)) return;

            
              document.Form1.hdActivityID.value = '';     
               strItemDs = document.Form1.hdActivityDtl.value;
               arrIDs = strItemDs.split('|');
               document.Form1.hdActivityID.value = arrIDs[0];
          
              
            }
          
           function MRPRefOnSelected()
            {
             
                if (IsBlank(document.Form1.hdMRPRefDtl.value)) return;
                document.Form1.hdMRPRefID.value = '';     
               strItemDs = document.Form1.hdMRPRefDtl.value;
               arrIDs = strItemDs.split('|');
               document.Form1.hdMRPRefID.value = arrIDs[0];
               document.Form1.hdMRPRefDate.value =arrIDs[1];
            }
         function CallAddVPOButton(VPOTypeID,IsCodeFeadble,VPONo,iDtFormat)
		    {
          
		        if(IsBlank(document.Form1.hdVendor.value))
		            {
                     
                      alert("Please Select <%=strVenderName%> !");
		               return false;
		            }
		    
         
        
                    if(IsBlank(document.Form1.txtDelvDate.value))
		            {
                      alert("Please Enter Delivery Date!");
		               return false;
		            }
              
               if(IsCodeFeadble=='1')
               {
                 if(IsBlank(document.Form1.txtIIPONo.value))
		            {
                     alert("Please Enter "+ VPONo +"!");
                     return false;
                    }
                 
               }

               


                return true;
		    }

     function callSubmit(VPOTypeID, IsFeedable) {
    var VPONo = "";
    VPONo = document.Form1.txtIIPONo.value;

    if (IsBlank(VPONo)) {
        alert("Please Enter <%=sValidationMsg %> !");
        return false;
    }

    if (VPOTypeID == "01") {
       
        if (! VPOMaterialData_Save()) {
            return false;
        }

        if (! Section_Save('TaxesCalculation', 1) ) {
           return false;
        }

         if (! AdvPaymentValidation()) {return false;}

         if (! TermACond_Save('TermsAndConditions') ) { return false;}


     }
    else if (VPOTypeID == "11") {
        if (! VPO_Save_11()) {return false;}
        if (! Section_Save('TaxesCalculation', 1)) {return false;}
        if (! AdvPaymentValidation()) {return false;}
        if (! TermACond_Save('TermsAndConditions') ) { return false;}

    }
    else if (VPOTypeID == "31") {
         VPOMRPRef_Save();

        if (! Section_Save('TaxesCalculation', 1)) {return false;}
        if (! AdvPaymentValidation()) {return false;}
        if (! TermACond_Save('TermsAndConditions') ) { return false;}
    
     }
    else if (VPOTypeID == "36") {
        VPOMRPRef_Save();
    
     }
    else {
        return false;
    }


    return true;
}      
    	


     function pLoad()
			{
				if(<%=Iif(blnRefresh,1,0)%>==1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnRefresh != null) 
				    window.opener.document.Form1.btnRefresh.click();
				
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
						
				if(<%=intCloseMe%>==1)	window.close();

                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(940, screen.availHeight - 20, true);" & vbNewLine)
	                End If
                %>
			}
       
       
//========================= Open Masters / Help ===================================
    	function CallForm(jGenID,jRowID, jType, jType2, jType3)
			{
				switch (jGenID) {
                case 'PACTIVITY'://Production Activity
                jsCallMasterForm('GEN_NAV','045','05','301085000');
                break;
                case '32'://Supplier
                jsCallMasterForm('ASS','16');
                break;
                case '34'://Processor
                jsCallMasterForm('ASS','17');
                break;
                case '36'://Job Work Order
                jsCallMasterForm('ASS','18');
                break;
                case '38':
                window.open("../../Master/General/GenRight.aspx?GenID=445&MainID=&GenTypeID=05&OptionID=301085000&Privilege=1&CommunityID=&mode=1","_blank","toolbar=no, status=yes, scrollbars");
                break;
                case '045':
                window.open("../../Master/General/GenRight.aspx?GenID=045&MainID=&GenTypeID=05&OptionID=301085000&Privilege=3&CommunityID=&mode=1","_blank","toolbar=no, status=yes, scrollbars");
                break;
                case 'COLIST' : 
    		            window.open("../../Master/AssociateMaster/AssoRight.aspx?GenTypeID=90&OptionID=301087000&AssociateTypeID=&AssoType=&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
                      
                case 'ADDVPO': //Add New Material
                window.open('VPOItemEntry.aspx?OptionID=<%=strOptionID%>&mode=1&VPOID=<%=strVPOTypeID%>&VPOCapID=<%=strVPOCaptionMainID%>&VPORowID=<%=strpRowIDHdr%>&pRowDtlID='); 
                break;

                case 'EDITVPO': //EDIT Material
                 window.open('VPOItemEntry.aspx?OptionID=<%=strOptionID%>&mode=2&VPOID=<%=strVPOTypeID%>&VPOCapID=<%=strVPOCaptionMainID%>&VPORowID=<%=strpRowIDHdr%>&pRowDtlID='+jRowID+'');
                break;
                    
                case 'COM': //Comment
                           window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowIDHdr%>&ContextType=87&ContextString=<%=Trim(strIIVPONo) %>&Mode=<%=intmode%>&MoreParam=&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				break;     
               case 'ENC': //Enclosures
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowIDHdr%>&ContextType=87&ContextString=<%=Trim(strIIVPONo) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				break;            
                default :
				      window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
                      break;
				   }             

            }
//========================= Open Masters / Help ===================================


function CancelPO(sButton)
{
                jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=345&OptionID=<%=strOptionID%>&CancelID=&CancelDs=&ReturnField=hdCancelReason&PostActionButton='+ sButton +'', 'Specify Cancellation Reason...', 1, false, false, 360, 250);
                return;
}	

      
function OnChangeCurrency()
       {   
                    var sCurrencyDs = GetValueByID('cboCurrency', 'cbo');
                    SetValueByID('tdCurrencyDs', 'html', sCurrencyDs); 
}	


function PrintDocs(jrptType,jRowID,jModule,jMode)
{
	    if(jMode > 0)
        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&module="+jModule+"&rptType="+jrptType+"");
	    else
    	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jrptType+"");
}


 function OpenItemHelp(HelpType,OptionID,txtText,txtID,btnID)
		    {  
             var Vendor="",ActivityID="",ItemID="",Search="",Param="";
                Vendor=document.Form1.hdVendorID.value;
                if(HelpType=="MRP_VPO01"){
                  Search=Vendor+"|"+ActivityID+"|"+ItemID;
                  jsCallMasterForm('VPO_MRPHelpPopUp',OptionID,HelpType,txtID,txtText,btnID,Search);

                }
                else if(HelpType=="MRP_VPO11"){
                ActivityID="<%=strpRowIDHdr %>";
                 Search=Vendor+"|"+ActivityID;
                 jsCallMasterForm('VPO_MRPHelp',OptionID,HelpType,txtID,txtText,btnID,Search); 
                }
                else {
                ActivityID=document.Form1.hdActivityID.value;
                ItemID=document.Form1.hdItemID_O.value;
                Search=Vendor+"|"+ActivityID+"|"+ItemID;
                jsCallMasterForm('VPO_MRPHelp',OptionID,HelpType,txtID,txtText,btnID,Search);
                }
  
			    
 }	
            

function VPO_AfterHeader(pRowID,OPtionID,VPOMainID, VPOID) {
if(<%=Iif(blnRefresh,1,0)%>==1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnRefresh != null) 
				    window.opener.document.Form1.btnRefresh.click();
parent.location = 'VPOEntry.aspx?OptionID='+ OPtionID+'&VPOMode=2&VPOMainID='+ VPOMainID+'&VPOID='+VPOID+'&pRowID='+pRowID+'';
 return;
}
function Close()
			{
				window.close();
			}


	
   </script>
    </div>
	<form id="Form1" method="post" runat="server">
    <input type="hidden" runat="server" id='hdvalid' name='hdvalid' value='' />
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
		<table cellpadding="1" cellspacing="0" width="100%" border="0">
        <!--==================================Top Header=============================================================-->
         <%  FrontObject.GetPageHeader("VPOENTRY",False, False, 5, 1, strVPOTypeDescr, "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
				<%--<tr class='GroupHead' height='26'>
					<td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;<%=strVPOTypeDescr%></a></td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
					</td>
				</tr>--%>
        <!--==================================Top Header=============================================================-->

        <!--==================================Button Header=============================================================-->
                <tr height='26'>
                    <td align="right" colspan='3' valign="top"  class="BorderLeft BorderBottom">&nbsp;
                        <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='192'/>

                        <input type="submit" name="btnReady" id="btnReady" value="Ready" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='192'/>
						<input type="button" name="btnCopy" id="btnCopy" value="Save As" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden" tabindex='192'/>
						<input type="submit" id="btnHold" name="btnHold" value="Hold..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
						<input type="button" id="btnCancel" name="btnCancel" value="Cancel..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
                        <input type="button" id="btnCancelSet" name="btnCancelSet" value="Set Cancel" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
                        <input type="submit" id="btnClose" name="btnClose" value="Close..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
						<input type="submit" id="btnDelete" name="btnDelete" value="Delete..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
						<input type="button" id="btnRework" name="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
                        <input type="submit" id="btnApprove" name="btnApprove" value="Approve..." runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px; visibility: hidden"/>
                        <input type="submit" name="btnAddVPO" id="btnAddVPO" value="Add PO" runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192'/>
                        <input type="submit" name="btnRefresh" id="btnRefresh" value="..." runat="server"  class="InputButtonBorder XXSmall" style="WIDTH:auto; HEIGHT: 20px; visibility:hidden;" tabindex='192'/>
                        
					</td>
					<td colspan='3' align="right" class="BorderBottom BorderRight">
                    <div style=" text-align:right; width:auto; display: inline-block;">
                        <cc1:C1Menu ID="mnuPOOptions" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                            ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                            VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
                            </div>
					</td>
				</tr>
        <!--==================================Button Header=============================================================-->

       <% If lblErrorMsg.Visible Then %>	
				<tr>
					<td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
				</tr>
		<%end if%> 	

        <!--========== VPO Header Start==========================================================================-->
        
         <!--==Company,Vendor,VPO Date-->
        
        <tr>

        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
        <a href="javascript:CallForm('COLIST')" id="aCompany" class="questions">Company&nbsp;</a>
        </td>
        <td  width="35%" class="BorderRight BorderBottom questext2" title="Select Company">
        <%
            Response.Write("<input id='hdCompanyID' name='hdCompanyID' type='hidden' value='" & sCompanyID & "' readonly class='InputNoBorder' style='width:100%'   />")
            'Added by anoop for disable fro dropdown list on compnay '
            'If intMode = 2 Then
            '    cboCompany.Enabled = False
            'End If
            %>

				    <asp:dropdownlist id="cboCompany" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="11" ></asp:dropdownlist>
				        <%
				            If Not cboCompany.Visible And cboCompany.Items.Count > 0 Then
				                Response.Write("&nbsp;")
				                If Trim(dtHdr.Rows(0).Item("CompanyID")) <> "" Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>")
				                Response.Write("" & cboCompany.SelectedItem.Text & "</a>&nbsp;")
			                ElseIf Not cboCompany.Visible Then
			                    Response.Write("&nbsp;")
				            End If
				            %>
		 </td>

        <td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;
        <a href="javascript:CallForm('<%=strVPOCaptionMainID %>')" id="LblVendorType" class="questions"><%=Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~02")) %>&nbsp;</a>
        &nbsp;
        </td> 
	    <td width="35%" class="BorderRight BorderBottom">
        <table width="100%">
         <tr>
         <td>
         <%
             Dim strVenID, strVenName As String : strVenID = "" : strVenName = ""
             If intMode = 2 Then
                 strVenID = dtHdr.Rows(0).Item("VendorID").ToString() : strVenName = dtHdr.Rows(0).Item("Vendor").ToString()
             ElseIf iCSID_Mode = 1 Then
                 strVenID = sCSID_VenID : strVenName = sCSID_VenName
             End If
             
             Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='" & strVenName & "' readonly class='InputNoBorder' style='width:100%'  placeholder='" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~02") & "' />")
             Response.Write("<input type='hidden' value='" & strVenID & "' name='hdVendorID' id='hdVendorID' TabIndex='15' >")
         %>
         </td>
         
         <td align="right">
         <%  
             If intMode = 1 Then
                 Response.Write("<IMG style='CURSOR: pointer' onclick='jsOpenHelp(" & Chr(34) & IIf(strVPOTypeID = "01", "994", IIf(strVPOTypeID = "11", "993", IIf(strVPOTypeID = "31", "995", "996"))) & Chr(34) & "," & Chr(34) & "hdVendor" & Chr(34) & "," & Chr(34) & "hdVendorID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'  " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~02", "Select") & "  >")
             End If
         %>
         </td>

         </tr>
         </table>
        </td>

        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;<%= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~20")) %>&nbsp;</td>
        <td nowrap  class="BorderRight BorderBottom" >
						 <%
						     If intMode = 2 Then
						         Response.Write(FrontObject.GetC1DateTextHTML("txtReciptDate", "hdReciptDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VPODate")), , iReadonlyMode = 1, True, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~20", "Select"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~20", "")))
						     Else
						         Response.Write(FrontObject.GetC1DateTextHTML("txtReciptDate", "hdReciptDate", "", , iReadonlyMode = 1, True, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~20", "Select"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~20", "")))
						     End If
						  %>
		</td>
       
        </tr>
  
        <!--==Status,Vendor Contact,VPO No-->
         <% If intMode = 2 Then%>
        <tr>
        <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;<%= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~16")) %> Status&nbsp;</td> 
        <td width="35%" class="BorderRight BorderBottom">
        <%
            If intMode = 2 Then
                
                Dim strValue, strToolTip As String
                strValue = FrontObject.VPOStatus(Val(dtHdr.Rows(0).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                strToolTip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strToolTip = IIf(dtHdr.Rows(0).Item("Status") = "50" And Trim(dtHdr.Rows(0).Item("CancelReason")) <> "", "title='header=[Cancelled] body=[" & Replace(Trim(dtHdr.Rows(0).Item("CancelReason")), "'", "&#039;") & "]'", "")
                End If
                Response.Write("&nbsp;<span class='Bold'>" & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & "</span>")
                Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strValue & "</sup></span>")

                Response.Write("<br />&nbsp;<span class=NinePX'>-&nbsp;created on:&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("recdt")) & "</span>")
            End If
                
		%>
        </td>

        <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">&nbsp;Contact Person&nbsp;	
         </td> 

	    <td width="35%" class="BorderRight BorderBottom">
					   
					        <asp:dropdownlist id="cboMerch" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="25" valign="Top"></asp:dropdownlist>
				            <%
				                If Not cboMerch.Visible And cboMerch.Items.Count > 0 Then
				                    Response.Write("&nbsp;<span class='questext2'>" & cboMerch.SelectedItem.Text & "</span>&nbsp;")
				                ElseIf Not cboMerch.Visible Then
				                    Response.Write("&nbsp;")
				                End If
				            %>
				      
				      
					</td>
       
      
       
   
    <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;<%= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCaptionMainID & "~" & strVPOCaptionMainID))%>&nbsp;</td>
        <td nowrap  class="BorderRight BorderBottom" >
		    <%
		        If intMode = 2 Then
		            Response.Write("<input type='text' id='txtIIPONo' name='txtIIPONo' class='InputNoBorder questext2 Bold' " & IIf(iReadonlyMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID), "", "readonly") & " value='" & Replace(dtHdr.Rows(0).Item("IIVPONo"), "'", "&#39;") & "' style='width: 150px' TabIndex='2' " & IIf(iReadonlyMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID), "Placeholder='Enter " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCaptionMainID & "~" & strVPOCaptionMainID)) & "'", "") & "/>")
		        End If
		        
		        
		    %>
		</td>

     </tr>
        <% End If%>
        <!--==Currency,DPlace,D Date-->

        <tr>
        
        <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle">   &nbsp;<a href="javascript:jsCallMasterForm('180', '')" class="questions">Currency</a>&nbsp;</td> 
	    <td width="30%" class="BorderRight BorderBottom questext2" title="Select Currency">
        	<asp:dropdownlist id="cboCurrency" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="26"></asp:dropdownlist>
				        <%
				            If Not cboCurrency.Visible And cboCurrency.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questext2'>" & cboCurrency.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboCurrency.Visible Then
				                Response.Write("&nbsp;")
                            End If
				        %>
        </td>
        
        <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;<%= CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~04")%> &nbsp;</td>
        <td width="30%" class="BorderRight BorderBottom">

        <table width="100%">
        <tr>
        <td>
        <%
            If intMode = 2 Then
                          
                Response.Write("<input type='hidden' id='hdhdDelvPlaceID' name='hdhdDelvPlaceID' value='" & dtHdr.Rows(0).Item("DelvPlace") & "' />")
                Response.Write("<input id='hdhdDelvPlace' name='hdhdDelvPlace' type='text' value='" & Replace(dtHdr.Rows(0).Item("DPlace"), "'", "&#39;") & "' " _
              & " onclick='' " _
              & " readonly class='InputNoBorder AncHomePage' style='width:90%' TabIndex='68' placeholder='" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~04") & "' />")
            Else
                Response.Write("<input type='hidden' id='hdhdDelvPlaceID' name='hdhdDelvPlaceID' value='' />")
                Response.Write("<input id='hdhdDelvPlace' name='hdhdDelvPlace' type='text' value='' " _
              & " onclick='' " _
              & " readonly class='InputNoBorder AncHomePage' style='width:90%' TabIndex='68' placeholder='" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~04") & "' />")
            End If
        %>
        </td>
        <td align="right">
              <%
                  If (iReadonlyMode > 0 And intMode = 2) Then
                      Response.Write("<img style='cursor: pointer' onclick='jsOpenHelp(" & Chr(34) & "793" & Chr(34) & "," & Chr(34) & "hdhdDelvPlace" & Chr(34) & ", " & Chr(34) & "hdhdDelvPlaceID" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & ""& IIf(strVPOTypeID="01"  Or strVPOTypeID="11","numVal2=1","") &"" & Chr(34) & ")' alt='Delivery Place' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='78' " & Trim(CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~04", "")) & " />")
                  ElseIf (intMode = 1) Then
                      Response.Write("<img style='cursor: pointer' onclick='jsOpenHelp(" & Chr(34) & "793" & Chr(34) & "," & Chr(34) & "hdhdDelvPlace" & Chr(34) & ", " & Chr(34) & "hdhdDelvPlaceID" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & ""& IIf(strVPOTypeID="01"  Or strVPOTypeID="11","numVal2=1","") &"" & Chr(34) & ")' alt='Delivery Place' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='78' " & Trim(CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~04", "")) & " />")
                  End If
                  
               %>
          </td>
        </tr>
        </table>
        </td>

        <td nowrap width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;<%= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~21"))%> &nbsp;</td>
         <td  class="BorderRight BorderBottom">
         <%                        
            
             If intMode = 2 Then
                 Response.Write(FrontObject.GetC1DateTextHTML("txtDelvDate", "hdDelvDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate")), True, iReadonlyMode > 0, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~21", "Select"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~21", "")))
             Else
                 Response.Write(FrontObject.GetC1DateTextHTML("txtDelvDate", "hdDelvDate", "", True, iReadonlyMode > 0, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~21", "Select"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCaptionMainID & "~21", "")))
             End If
            
             
         %>
        </td>

        </tr>

        <!---->
         <% If intMode = 1 And CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID) Then%>
         <tr >
         <td  nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;<%= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCaptionMainID & "~" & strVPOCaptionMainID))%>&nbsp;</td>
        <td nowrap  class="BorderRight BorderBottom" >
		    <%
		       
		        Response.Write("<input type='text' id='txtIIPONo' name='txtIIPONo' class='InputNoBorder questext2 Bold' " & IIf(iReadonlyMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID), "", "readonly") & " value='' style='height:22px;width: 150px' TabIndex='2' " & IIf(iReadonlyMode > 0 And CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID), "Placeholder='Enter " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCaptionMainID & "~" & strVPOCaptionMainID)) & "'", "") & "/>") 
		        
		    %>
		</td>
         <td nowrap  colspan='4' class="BorderRight BorderBottom" ></td>
         </tr>
         <% End If%>
        <!---->
        <!--========== VPO Header Payment Term-->
        <tr height='22'>
        <td  nowrap width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;Payment Term&nbsp;</td>
          <td width="30%" class="BorderRight BorderBottom questext2" title="Select Currency">
        	<asp:dropdownlist id="cboPaymentTerm" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="26"></asp:dropdownlist>
            </td>
             <td nowrap  colspan='4' class="BorderRight BorderBottom" ></td>
        </tr>
        <!--========== VPO Header Payment Term-->

        <!--========== VPO Header End==========================================================================-->

        <!--========== Yellow Band==========================================================================-->
        <tr><td class="FourPX" valign="middle" colspan="6">&nbsp;</td></tr>
 
        
        <%
            If intMode = 2 Then
                Response.Write("<tr class='yellow'><td align='center' valign='middle' colspan='6'>")
                               
                Dim strCommText, strCommStyle As String
                strCommText = "" : strCommStyle = ""
                strCommText = POFxn.GetCommentText("87", Trim(strpRowIDHdr), strCommStyle, CommonFxn.User.ID, True)
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & ")' class='questext " & strCommStyle & "' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Comments") & " >" & strCommText & "</a>")
                Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "ENC" & Chr(34) & ")' class='questext" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Enclosures") & " >" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
                
                              
                Response.Write("</td></tr>")
            End If
         %>

         
          </td></tr>
         <tr><td class="FourPX" valign="middle" colspan="6">&nbsp;</td></tr>
          <tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
        <!--========== Yellow Band==========================================================================-->
            
            <!-- following <tr> added by mohit on 31 Mar 2015; to Display Send Mail button  -->
            <tr>
                <td width='100%' colspan='6' valign='top'>                    
                    <% DisplayIntimationDtl() %>
                </td>
            </tr>

                   
             <tr>
             <td nowrap width="100%" colspan='6'  valign="top">
           
            </td>
            </tr>
           <tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
             
            </table>

            <table cellpadding="1" cellspacing="0" width="100%" border="0">

            <tr><td width='100%' colspan='6' valign='top'>       
       
        
    <!--===== TabList Div =====================================================================================-->
    <div style="padding:0 4px 0 4px;">
    <table border="0" cellpadding="0" cellspacing="0" width="100%" >
        <tr>
         <td class="tablistWrapper" >
            <div class="tablist" style="<%=IIf(IsTabView = 0,"display:none;","")%>" >
                <ul id="tabUL1">  
                    <li><a id = "exHdrMRPItemDetailTable_a" onclick="MakeMeSelected(this.id,'exHdrMRPItemDetailTable')"; ><strong>Item Output</strong></a></li>
                    <li><a id = "exHdrVPOMRPRefTable_a" onclick="MakeMeSelected(this.id,'exHdrVPOMRPRefTable')"; ><strong>MRP Ref</strong></a></li>
                    <li><a id = "exHdrVPOItemDetailsT_a" onclick="MakeMeSelected(this.id,'exHdrVPOItemDetailsT')"; ><strong>Material Details</strong></a></li>
                    <li><a id = "exHdrVPOCalculation_TBL_a" onclick="MakeMeSelected(this.id,'exHdrVPOCalculation_TBL')"; ><strong>SPO Calculation</strong></a></li>
                    <li><a id = "exHdr<%=sTermsAndConditions %>_TBL_a" onclick="MakeMeSelected(this.id,'exHdr<%=sTermsAndConditions %>_TBL')"; ><strong>Terms And Conditions</strong></a></li>
                    <li><a id = "exHdrPORemarks_a" onclick="MakeMeSelected(this.id,'exHdrPORemarks')"; ><strong>Remarks</strong></a></li>                   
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
    <div class="tablistContainer" style="<%=IIf(IsTabView = 0,"border:0; margin:0; padding:0;","")%>">
        
        <% If (("_31_36_").IndexOf(strVPOTypeID) > 0) And intMode=2 Then
                VPO_ItemOutputHdr()
            End if %>

        <% If (("_31_36_").IndexOf(strVPOTypeID) > 0) And intMode=2 Then      
                 VPO_ItemMRPRef()
            End if %>
        
        <% If intMode = 2 And ("_01_11_").IndexOf(strVPOTypeID) > 0 Then
                VPO_DetailPart()
            End If%>
        
        <%  If intMode = 2 And ("_01_11_31_").IndexOf(strVPOTypeID) > 0 Then
                DisplayVPOCalculation()
            End If%>

        <%  If intMode = 2 And ("_01_11_31_").IndexOf(strVPOTypeID) > 0 Then
                DisplayVPOTermsAndConditions(sTermsAndConditions, "Terms And Conditions")
            End If%>
        
        <%  If intMode = 2 Then
                DisplayRemarks()
            End If%>
        
    </div>
    <!--===== TabList Container Div End =====================================================================-->


       </td></tr>
        </table>
        <% Response.Write("<input type='hidden' id='hdSelectedTab' name='hdSelectedTab' value='" & Request("hdSelectedTab") & "'/>") %>
         	<%  FrontObject.GetPageFooter("VPOENTRY", False, True, 5, 1, "<div class='XXSmall Italic'>&nbsp;" & strAuditLog & "</div>", "<div class='XXSmall Italic'><font>All dates are in dd/MMM/yyyy Format&nbsp;</font></div>")%>
			<input type="hidden" name="hdStatus" id="hdStatus" />
           
			
		    <input type="hidden" id="hdCancelReason" name="hdCancelReason" value="" />
            <input type="hidden" id="CancelDs" name="CancelDs" value="" />

         
            
             <input id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 0px;height: 0px; visibility: hidden" type="Submit"/>

          <!-- ----------------------------------------------------------------------- -->
            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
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
    </cw1:C1Window>

    <cw1:C1Window ID="C1Window2" runat="server" StartPosition="Parent" AllowMove="True"
        OnEscPressedClose="True"  >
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
           <table id="TBL_WORK" name = "TBL_WORK" width="100%" cellspacing='0' cellpadding='1'  border='0'>           
          </table>
          </ContentTemplate>
    </cw1:C1Window>
    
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
           <table id="MRP_Rate_Email_Table" name = "MRP_Rate_Email_Table" width="100%" cellspacing='0' cellpadding='1'  border='0'>           
          </table>
          <div style="text-align:right; margin-top:4px;">
          <div id ="dvSuccessMsg" name="dvSuccessMsg" style="font-weight:bold;"></div>
          <input type='button' id='btnSendIntimationNow' name='btnSendIntimationNow' onclick="javascript:SendMRPRateIntimation()" value="Send Mail" style='width:100px; height: 24px; margin-left: 4px; float:right ; visibility:hidden;' class='InputButtonBorder XXSmall' />
          <input type='hidden' id='hdMRPRateIntimationEmailList_Save' name='hdMRPRateIntimationEmailList_Save' value="" />

          </div>          
        </ContentTemplate>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
        </form>
	</body>
</html>
