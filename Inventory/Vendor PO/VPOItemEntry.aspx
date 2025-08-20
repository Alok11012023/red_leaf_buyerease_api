<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VPOItemEntry" CodeFile="VPOItemEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPOItemAddEntry" runat="server">
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0"> 
    <div runat="server">
    <script type="text/javascript" language="javascript">
		
    // =================== Save Validations =========================================================================
        function CallSubmitButton(VPOID) {


            if (!Valid_common()) return false;
            if (VPOID == '01') {
                if (!VPOMRPREfValidation()) return false;
                if (!valid_01()) return false;
            }

            if (VPOID == '11') {
                if (!VPOMRPREfValidation()) return false;
                if (!valid_11()) return false;

            }

            return true;
        }
    // =================== End - Save Validations ===================================================================

    // =================== Help & masters ===========================================================================
	
		  
		function CallForms(jNo)
		    {
		       switch (jNo) {
    		        case 6 :        // Item Master NAV
    		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
    		        case 61 :        // Item Master Entry
    		            if(IsBlank(document.Form1.hdItemID.value)) return;
    		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + document.Form1.hdItemID.value + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
    		        case 7 :        // Color Help - General Master
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/General/GenRight.aspx?OptionId=301085000&GenID=010&GenTypeID=05&Param=","_blank","toolbar=no, status=yes, scrollbars");
		        	        break;		
    		        case 8 :        // Product Help - General Master
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/General/GenRight.aspx?OptionId=301085000&GenID=035&GenTypeID=05&Param=","_blank","toolbar=no, status=yes, scrollbars");
		        	        break;		
		        	case 9 :        // Size Help - General Master
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/General/GenRight.aspx?OptionId=301085000&GenID=025&GenTypeID=05&Param=","_blank","toolbar=no, status=yes, scrollbars");
		        	        break;	
    		        default:	
        		            break;	
    		        }		
		    }	
    // =================== End - Help & masters =====================================================================
    
		function Close()
			{
				window.close();
			}

			function VPO_AfterHeader(pRowID, OPtionID, strVPOTypeID, VPOCapID, sHdrID, PLoad, RootPath) {

			    var sUrl = "", sParam = "";
			    sUrl = "/Inventory/Vendor PO/VPOItemEntry.aspx";
			    sParam = "OptionID=" + OPtionID + "&mode=2&VPOID=" + strVPOTypeID + "&VPOCapID=" + VPOCapID + "&VPORowID=" + sHdrID + "&pRowDtlID=" + pRowID + "&PLoad=" + PLoad + "";

			    OpenFormParamEx(RootPath + sUrl, sParam, '', '', 2);
			    return false;
			    //window.open('VPOItemEntry.aspx?OptionID=' + OPtionID + '&mode=2&VPOID=' + strVPOTypeID + '&VPOCapID=' + VPOCapID + '&VPORowID=' + sHdrID + '&pRowDtlID=' + pRowID + '&PLoad=' + PLoad + '&PObj=' + PObj + '', "_self");
			}



        </script>
    </div>
		<form id="Form1" method="post" runat="server">
          <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
			<table cellpadding="2" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' height='22'>
					<td nowrap align="left" colspan="8">Add Item to <%= strVPODescr%>&nbsp;</td>
					<td noWrap colspan="2" align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()" />&nbsp;
					</td>
				</tr>
		       
				    <tr height='26'>
					    <td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom">&nbsp;
                         <%If lblErrorMsg.Visible Then%>
						    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
                         <%End If%>
					    </td>
                        <td  colspan="6" valign="top" class="BorderBottom" align="right">&nbsp;
                           <input type="submit" name="btnAddItem" id="btnAddItem" value = 'Save Material' runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 22px" TabIndex='45' />
                        <input type="submit" name="btnSubmit" id="btnSubmit" value = 'Update Material' runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 22px" TabIndex='45' />
                        <input type="submit" name="btnDelete" id="btnDelete" value = 'Delete Material' runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 22px" TabIndex='45' />
                        &nbsp;</td>
				    </tr>
		      
                

                
               
                   
                   
                   <!--Work For Detail-->
                                                           
                       <%VPO_MaterialDtl()%>
                    
                   <!--Work For Detail--> 

                 <tr >
                <td noWrap colspan="10" align="left"><br />
               </td>
                </tr>


                

                <tr>
                <td noWrap colspan="10" align="left">
                 <% If ("_11_").IndexOf(strVPOID) > 0 Then%>
                       <%MaterialProcess()%>
                 <% End If%>
                </td>
                </tr>

                
             

                <tr>
                <td noWrap colspan="10" align="left">
                 <% If ("_31_36_11_").IndexOf(strVPOID) > 0 Then%>
                       <%IssueMaterial()%>
                     <% End If%>
                </td>
                </tr>


                <tr >
                <td noWrap colspan="10" align="left">
                <%MRPRef()%>
               </td>
                </tr>


                 <tr>
                <td noWrap colspan="10" align="left">
                
                       <%DisplayRemarks()%>
               
                </td>
                </tr>
             
			    <tr><td colspan="10" class="FourPX" nowrap>&nbsp;</td></tr>
			    
		        <tr>
		            <td colspan="10" align="center" nowrap>&nbsp;
				     
			        </td>
		        </tr>

			    <tr><td colspan="10" class="FourPX" nowrap>&nbsp;</td></tr>
			    <tr>
			        <td align="left" colspan="10" valign="top" class="silver XXSmall BorderPageBottom">
					    &nbsp;Use the above links to navigate to the respective masters and add particular(s).<br />
					    &nbsp;Refresh the page to proceed further.
				    </td>
           
			    </tr>
			</table>
            <div style="display:none">
             <input type="button" id="btnMRPRefHelpSelected" name="btnMRPRefHelpSelected" value="" onclick="javascript:LoadMRPRefDetails(0)"  />
        </div>
        <!-- ----------------------------------------------------------------------- -->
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
