<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProductionFeedBack" CodeFile="ProductionFeedBack.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="hdrProductionFeedBack" runat ="server" >
        <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    	<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
        <div id="Div1" runat ="server">
		<script type="text/javascript" language="javascript">
    function ChangeFormMode(jFormMode)
        {
            switch (jFormMode) {
                case 1:         // Add Production Feedback
                        break;
                case 2:         // Edit Last Production Feedback
                        break;
                case 5:         // Save Production Feedback
                        if(!ValidateProductionDetails()) return;
                        break;
                case 7:         // Delete Last Production Feedback
                        if(!confirm('The action shall delete the last production feedback permanently.\n\nAre you sure to continue?')) return;
                        break;
                case 0:         // Load Production Log
                        break;
                default:         // 
                        return;
                }
            document.Form1.hdFormMode.value = jFormMode;
            document.Form1.btnPageReload.click();
        }
    function ValidateProductionDetails()
        {
            var jExtended = false, jExDate='';
            
            // Check If Date is Not specified
            if(IsBlank(document.Form1.txtProductionDt.value)) {
                    alert('Please specify Production Date');
                    document.Form1.txtProductionDt.focus()
                    return false;
                }

            if(!IsBlank(document.Form1.hdLastProductionDt.value)) {
                   if( compareDateV5(document.Form1.hdLastProductionDt.value, document.Form1.txtProductionDt.value, 0) >= 0) {
                        alert('The Production feedback has already been provided for '+document.Form1.hdLastProductionDt.value+'.\n\nPlease provide the production details for a later date only.');
                        return false;
                    }
                }

            return true;
        }
        
        function CheckProdQty(jIdx)
            {
                if(document.Form1.txtProdQty == null) return;

                if(document.Form1.txtProdQty.length == null) {
                        document.Form1.txtProdQty.value = getNumeric(document.Form1.txtProdQty.value);
                        document.Form1.txtProdQty.style.borderColor = ( (getNumeric(document.Form1.txtProdQty.value) + getNumeric(document.Form1.txtProdQtyTD.value) > getNumeric(document.Form1.txtToProdQty.value)) ? 'red' : '');
                    }
                    else {
                        document.Form1.txtProdQty[jIdx].value = getNumeric(document.Form1.txtProdQty[jIdx].value);
                        document.Form1.txtProdQty[jIdx].style.borderColor = ( (getNumeric(document.Form1.txtProdQty[jIdx].value) + getNumeric(document.Form1.txtProdQtyTD[jIdx].value) > getNumeric(document.Form1.txtToProdQty[jIdx].value)) ? 'red' : '');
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
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&Mode=&pRowID="+jRowID+"&Param=");
            				break;	           	
            		case 'POI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=<%=IIf(Val(strPOTypeID) > 50, "302015000", "301015000")%>&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				break;	           	
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }

	function Close()
		{
			window.close(); 
		}
	function pload()
		{
		    <%
                If intRefreshParent = 1 Then
	                Response.Write("if( window.opener != null && window.opener.document.Form1 != null)" & vbNewLine)
	                Response.Write("window.opener.document.Form1.submit();" & vbNewLine)
	            End If	            
                If intRefreshParent = 1 Then Response.Write("window.close();" & vbNewLine)
	        %>
	        if(document.Form1.txtProductionDt != null) document.Form1.txtProductionDt.focus();
		}
        </script>
        </div>
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
			<%
			    DisplayPOItemHeader()
			    DisplayProductionLog()
			    DisplayProductionFeedbackEntry()
			    ' ======================================================================================================

			    Response.Write("<input id='hdTask' type='hidden' name='hdTask' />")
			    Response.Write("<input id='hdFormMode' type='hidden' name='hdFormMode' value='" & intFormMode & "' />")
			%>
			<% If lblErrorMsg.Visible Then %>
			    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			<% End If %>
			<input type="button" name="btnUpdate" id="btnUpdate" value="Update" runat="server" style="Width: 0px; Height: 0px; visibility: hidden;" />
			<input type="button" name="btnRemove" id="btnRemove" value="Delete" runat="server" style="Width: 0px; Height: 0px; visibility: hidden;" />
			<input type="button" name="btnPageReload" id="btnPageReload" value="Refresh" runat="server" style="Width: 0px; Height: 0px; visibility: hidden;" />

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
