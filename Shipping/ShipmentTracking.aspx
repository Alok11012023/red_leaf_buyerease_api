<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ShipmentTracking" CodeFile="ShipmentTracking.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPOAddEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
        <style type="text/css">
            .lnkAdd
            {
            	font-weight:bold;            	
            	color:#0F6AA2;
            	text-decoration:none;            	
            }
        </style>
</head>
	<body onload="OnLoad()" style="margin: 0 0 0 0"> 
    <div runat="server">
     
    <script type="text/javascript" language="javascript">
        function callSubmit() {
            ShipmentTracking_Save();
            SetAttributeByID('btnUpdate', '', 'click');
        }
        function OnLoad() {
            var height = 600;
            var width = 900;
            if (!IsBlank('<%=DraftmailID %>')) {
                var win = window.open("../Email/SendEmail.aspx?OptionID=301060000&pRowID=<%=DraftMailID%>", "_blank", "height=" + height + ",width=" + width);
                win.moveTo((screen.availWidth - width) / 2, (screen.availHeight - height) / 2);
            }
        }
        </script>
    </div>

		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager runat="server"  ID="PO" EnablePageMethods="true" ></asp:ScriptManager>
			<table cellpadding="2" cellspacing="0" width="100%" border="0">
                <tr class='GroupHead' height='20'>
                    <td colspan='7'>&nbsp;Shipment Tracking&nbsp;</td>
                    <td align='right'>
                        <input id='btnExit' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' name='btnExit'>&nbsp;
                    </td>
                </tr>
				<tr height='26'>
					<td  valign="top" align="left">						
					</td>
                    <td nowrap align="left" colspan="4" class="questext2">
                        &nbsp;Search
                        <input id="txtSearch" class="InputText" type="text" style="width: 180px; height: 20px"
                        name="txtSearch" runat="server" />
                        <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                        type="button" value="Go" name="btnSearchGo" runat="server" />
                        <%
                        sValue = "jsOpenReport(" & Chr(34) & "ShipTrack" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                            & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
                        Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
                            & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                        %>
                        <input id="btnRefresh" class="InputNoButtonBorder" style="width: 0px; height: 0px;
                            visibility: hidden;" type="button" value="" name="blnRefresh" runat="server" />

                        Customer : <asp:DropDownList ID="ddlCustomer" runat="server" AutoPostBack="true" ></asp:DropDownList>
                    </td>

                    <td nowrap align='left'>
                        <%  
                        Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                        Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                        If intTotalPages > 1 And intSelectedPage > 0 Then
                            Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                        End If
                        If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                            Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick=' GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                        End If
                        'End If
                        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                        Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
                        %>
                        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh'
                            style='width: 0px; height: 0px; visibility: hidden' />
                        <input type='button' runat='server' id='btnView' name='btnView' value='View' style='width: 0px;
                            height: 0px; visibility: hidden' />
                        <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
                            &nbsp;
                        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
                    </td> 
                    <td colspan="2" align='right'>
                        <input id='btnSave' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='callSubmit()' type='button' value='Save' name='btnSave'/>
                        <input id='btnDelete' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='BulkAction()' type='button' value='Delete' name='btnDelete'/>
                        <input id='btnProcess' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='ST_Process()' type='button' value='Process' name='btnProcess'/>
                        <input id='btnEmail' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='sendMail()' type='button' value='Send Email' name='btnEmail'/>                        
                        <input id="btnClose" class='InputButtonBorder XXSmall' style='width:70px;height: 20px' type='button' value='Close' onclick='ST_Close()' name='Close'/>
                    </td>                    
				</tr>
			</table>

            <%
                Response.Write("<table id='ShipmentTracking_Table' cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr class='silver' height='40px'>")
            
             
                ' Select
                Response.Write("<td nowrap align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Select&nbsp;")
                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkST_Select','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='0' />")
                Response.Write("</td>")
                
                ' Message
                Response.Write("<td nowrap align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>")
                
                Response.Write("</td>")
            
                ' Planning No.
                Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Planning Description&nbsp;</td>")
            
                ' Sr. No.
                Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Sr. No.&nbsp;</td>")
            
                ' Customer
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Customer&nbsp;</td>")
            
                ' Vendor
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Vendor&nbsp;</td>")
            
                ' Invoce No
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Invoice&nbsp;</td>")
            
                ' Sample No.
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Sample&nbsp;</td>")
            
                ' PO Nos
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;PO&nbsp;</td>")
            
                ' Invoice Amt
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Invoice Amt&nbsp;</td>")
            
                ' Documents Received Date
                Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Dox Recd. Date&nbsp;</td>")
            
                ' Inspection Date
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Insp. Date&nbsp;</td>")
            
                ' Ex-Factory Date
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Ex-Factory Date&nbsp;</td>")
            
                ' Cargo Received Date
                Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Cargo Received Date&nbsp;</td>")
            
                ' Stuffing Date
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Stuffing Date&nbsp;</td>")
            
                ' Invoice Packing Details
                Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Invoice Packing Details&nbsp;</td>")
            
                ' Remarks
                Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Remarks&nbsp;</td>")
            
                ' Port Of Loading
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Port Of Loading&nbsp;</td>")
            
                ' BL
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;BL No.&nbsp;</td>")
            
                ' AWB No
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;AWB No.&nbsp;</td>")
    
                ' Vessel Name
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Vessel Name&nbsp;</td>")
    
                ' Actual ETD
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;ETD&nbsp;</td>")
            
                ' ETA
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;ETA&nbsp;</td>")
            
                ' Invoice to Billing A/C
                Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Invoice to Billing A/C&nbsp;</td>")
            
                ' Documents sent to Customer
                Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Documents sent to Customer&nbsp;</td>")
            
                ' Vendor Payment Received Date
                Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Vendor Payment Received Date&nbsp;</td>")
            
                ' Documents Courier No.
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Documents Courier No.&nbsp;</td>")
            
                ' Courier Company Name
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Courier Company Name&nbsp;</td>")
            
                ' Stage
                Response.Write("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Stage&nbsp;</td>")
           
                Response.Write("</tr>")
                Response.Write("</table>")
                ' ---------------------------------------------------------------       

                Response.Write("<tr><td colspan='8' class='NinePX'>&nbsp;</td></tr>")
                Response.Write("<tr><td colspan='8' class='NinePX'>&nbsp;</td></tr>")
                ' ==================================================================================================================
         
                Response.Write("<tr><td colspan='8' class='NinePX'>&nbsp;</td></tr>")
                Response.Write("</table>")
                
                Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
                Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
            %>
            <input type="button" id="btnUpdate" name="btnUpdate" value="Update" style="width: 0px; height: 0px; display:none;" runat="server" />
            <input type="button" id="btnSendMail" name="btnSendMail" value="Send Mail" style="width: 0px; height: 0px; display:none;" runat="server" />
            <input type="hidden" id="hdSaveString" name="hdSaveString" runat="server" />
            <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />

            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
			    Height="170px" Width="200px" 
			    WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
			    VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
			    UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
			    ClientOnAfterClose="HideC1Calendar">
	        </cal1:C1Calendar>

                <script src="../Scripts/jquery-1.10.2.js" type="text/javascript"></script>
                <script src="../Scripts/jquery-ui.js" type="text/javascript"></script>
                <link href="../Scripts/jquery-ui.css" rel="stylesheet" type="text/css" />

                <img src="../sysImages/loading.gif" style="display:none;" />
		</form>         
	</body>
</html>
