<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SmplTechSpec" CodeFile="SmplTechSpec.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSmplTechSpec" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
		
    // ================================================================
    function callSubmit()
        {
		    if(document.Form1.txtTitle == null) return true;
			var str = '';
			//------------ Validations --------------------------------
			if(document.Form1.txtTitle.length == null)
			    {
	                if(IsBlank(document.Form1.txtTitle.value) && !document.Form1.chkTSRemove.checked)
                        {
                            alert("Please specify the Title");
                            document.Form1.txtTitle.focus();
                            return false;    
                        }

	                if(IsBlank(document.Form1.txtExtractDescr.value) && !document.Form1.chkTSRemove.checked)
                        {
                            alert("Please specify the Extract of the Attachment");
                            document.Form1.txtExtractDescr.focus();
                            return false;    
                        }
					str += ( IsBlank(str) ? "" : "|~!")
						+ document.Form1.hdSpecRowID.value
						+ '|' + document.Form1.txtTitle.value
						+ '|' + document.Form1.txtExtractDescr.value
						+ '|' + ((document.Form1.rdIsDeafult.checked) ? 1 : 0)
						+ '|' + ((document.Form1.chkTSApprove.checked) ? 1 : 0)
						+ '|' + ((document.Form1.chkTSRemove.checked) ? 1 : 0);
	            }
			else
			    {
			        for(i=0;i<document.Form1.txtTitle.length;i++)
						{
			                if(IsBlank(document.Form1.txtTitle[i].value) && !document.Form1.chkTSRemove[i].checked)
		                        {
		                            alert("Please specify the Title");
		                            document.Form1.txtTitle[i].focus();
		                            return false;    
		                        }

			                if(IsBlank(document.Form1.txtExtractDescr[i].value) && !document.Form1.chkTSRemove[i].checked)
		                        {
		                            alert("Please specify the Extract of the Attachment");
		                            document.Form1.txtExtractDescr[i].focus();
		                            return false;    
		                        }
							str += ( IsBlank(str) ? "" : "|~!")
								+ document.Form1.hdSpecRowID[i].value
								+ '|' + document.Form1.txtTitle[i].value
								+ '|' + document.Form1.txtExtractDescr[i].value
								+ '|' + ((document.Form1.rdIsDeafult[i].checked) ? 1 : 0)
								+ '|' + ((document.Form1.chkTSApprove[i].checked) ? 1 : 0)
								+ '|' + ((document.Form1.chkTSRemove[i].checked) ? 1 : 0);
		                }
			    }
			//------------End  Validations --------------------------------    
			document.Form1.hdSave.value=str;
			return true;
        }
    // ================================================================

        function UploadFile()
            {
			    if(!IsBlank(document.Form1.inpfileup.value))
			        document.Form1.btnUpload.click();
            }
            
        function GenerateUsingTemplate()
            {
                if(IsBlank(document.Form1.hdTemplateID.value)) return;
		        document.Form1.btnGenerateUsingTemplate.click();
            }

        function SelectTemplate()
            {
				window.open("../helps/HelpForm.aspx?HelpNo=34&IdField=hdTemplateID&TextField=txtTemplateDescr&TextAlso=T&SearchOn=MainID='<% =strTemplateTypeID%>'","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
            }    

            
        function CallCompliance(jCustID, jVendID)
            {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceCustomerVendor.aspx?OptionID=<%=strOptionID%>&CustomerID="+jCustID+"&VendorID="+jVendID+"","_blank","toolbar=no, status=yes, scrollbars");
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
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEM' :     // Team
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'LR' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	
            		case 'SET':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'SR':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"&Param=");
            				break;	           	
                    case 'HIS':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplNav.aspx?OptionID=<%=strOptionID%>&mode=&RefID="+jRowID+"&DtlID=&ItemID=");
            				break;
            		case 'SAMPLETNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jRowID+"&rptType="+jGenID+"");
            				break;			
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }
    	    
	    function EditGenDef(jGenID,jMainID)
			{
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+'&MainID='+jMainID+'&pRowID=&GenTypeID=05&OptionID=301085000',"_blank","toolbars=no, scrollbars, status=no, width=600, height=400");
				return;
			}

            
            //==============================================================

		function exit()
			{
				window.close();
			}
		function pload()
			{
			}
		
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
		    <!--========== SR Header ==========================================================================-->
		    <table cellspacing='0' cellpadding='2' width='100%' border='0'>
                <tr class='GroupHead' height='20'>
	                <td colspan='5'>&nbsp;<%=IIf(Trim(strTemplateTypeDs) = "", "Technical Specification", Trim(strTemplateTypeDs))%>&nbsp;</td>
                    <td align='right'>
                        <input id='btnClose' class='InputTopButton' onclick='javascript:exit()' type='button' value='Exit' name='btnClose'>&nbsp;
                    </td>
                </tr>
		        <% If lblErrorMsg.Visible Then %>	
			        <tr>
				        <td align="left" colspan="6" valign="top" class="BorderLeft BorderRight">
					        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				        </td>
			        </tr>
		        <%End If%>    
		        <%
                    
                    DisplaySRHeader()
                %>
                <tr>
                    <!------ Compliance ------------------------------------------------------->
                    <td class='BorderLeft BorderBottomSilver' nowrap='nowrap' valign='middle' width='2%'>
                        &nbsp;Compliance&nbsp;</td>
                    <td class='BorderLeft BorderBottomSilver' nowrap='nowrap' width='38%'>
                        <%
                            Dim blnCompliant As Boolean
                            blnCompliant = POFxn.IsVendorCompliant(dtContextInfo.Rows(0).Item("CustomerID"), dtContextInfo.Rows(0).Item("VendorID"))
                            Response.Write("<a href='javascript:CallCompliance(" & Chr(34) & dtContextInfo.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("VendorID") & Chr(34) & ")' class='SmallCaps " & IIf(blnCompliant, "AncHomePage", "ErrorMessage Bold") & "'>")
                            Response.Write("" & IIf(blnCompliant, "Pass", "Fail") & "</a>")
                        %>
                    &nbsp;</td>
                    <!------------------------------------------------------------------------->
                    <td class='BorderLeftSilver BorderBottomSilver' valign='middle' align='center' nowrap width='2%'>&nbsp;
                        <input id='btnUpdate' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Update' name='btnUpdate' runat='server' />
                    &nbsp;</td>
                    <td class='BorderBottomSilver BorderRightSilver' valign='middle' align='right' nowrap width='38%'>&nbsp;
					    <input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall" onchange='UploadFile()' style="width:70px; height: 20px" />&nbsp;
                    </td>
                    <td class='BorderBottomSilver BorderRight' valign='middle' align='center' nowrap width='2%'>
					    <%
					        If intMode > 0 Then Response.Write("&nbsp;<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "030" & Chr(34) & "," & Chr(34) & strTemplateTypeID & Chr(34) & ")'>Template</a>")
					    %>
                     &nbsp;</td>
                    <td class='BorderBottomSilver BorderRightSilver' valign='middle' align='center' nowrap width='18%'>
					    <%
					        If intMode > 0 Then
					            Response.Write("<input id='btnTemplate' class='InputButtonBorder XXSmall' style='WIDTH: 70px; HEIGHT: 20px' type='button' value='Use...' name='btnTemplate' onclick='SelectTemplate()' />")
					            Response.Write("<input id='txtTemplateDescr' name='txtTemplateDescr' type='text' value='' readonly style='width:0px; height: 0px' onfocus='GenerateUsingTemplate()' />")
					            Response.Write("<input id='hdTemplateID' name='hdTemplateID' type='hidden' value='' />")
					        End If
					    %>
                    &nbsp;</td>
                </tr>
		    </table>
		    <!--===============================================================================================-->
	        <%
                DisplaySpecList()
            %>
            <input id='btnGenerateUsingTemplate' style='WIDTH: 0px; HEIGHT: 0px; visibility: hidden' type='submit' value='Generate' name='btnGenerateUsingTemplate' runat='server' />
            <input id='btnUpload' style='WIDTH: 0px; HEIGHT: 0px; visibility: hidden' type='submit' value='Upload' name='btnUpload' runat='server' />
            <input type="hidden" id="hdSave" name="hdSave" />
        </form>
	</body>
</html>
