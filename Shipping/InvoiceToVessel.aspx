<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.InvoiceToVessel" CodeFile="InvoiceToVessel.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="hdrInvoiceToVessel" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    	<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
    </head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
		<script type="text/javascript" language="javascript">

        function OnCheckIncludeSailedVessel(jCalledFrom){
                if(jCalledFrom == 0) 
                    document.Form1.chkIncludeSailedVessel.checked = !document.Form1.chkIncludeSailedVessel.checked;
                document.Form1.btnSearchGo.click();
            }

        function AddAWBBL(){
                parent.location="VesselAWBEntry.aspx?OptionID=<%=strOptionID%>&HdrID=<%=strVesselID%>&pRowID=&Mode=2&flag=1&CustomerID=<%=Trim(strInvoiceCustomerID)%>&VendorID=<%=Trim(strInvoiceVendorID)%>&InvoiceHdrID&InvoiceHdrID=<%=strInvoiceHdrID%>";
            }
        function SelectAWB(jAWBID){
                document.Form1.hdAWBID.value = jAWBID;
               if(document.Form1.btnLinkAWB != null) document.Form1.btnLinkAWB.click();
            }
        function AddVessel(){
                parent.location="VesselEntry.aspx?OptionID=<%=strOptionID%>&pRowID=&EntryMode=1&InvoiceRowID=<%=strInvoiceHdrID%>";
            }
        function SelectVessel(jVesselID)  {
                parent.location = "InvoiceToVessel.aspx?OptionID=<%=strOptionID%>&InvoiceHdrID=<%=strInvoiceHdrID%>&VesselID=" + jVesselID + "";
            }
       
		function pload() {
		    InitJS('InvoiceToVessel', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
			}
		
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
			    <tr class="GroupHead" style="height:24">
				    <td colspan='4'>&nbsp;Select <%=IIf(Trim(strVesselID) <> "", "AWB/BL", "Vessel")%></td>
					<td align="right" colspan="2">
						<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnHome" />
					</td>
			    </tr>
			    <tr style="height:24">
				    <td noWrap align='left' colspan="2">
					    &nbsp;Search
					    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
					    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
				        <%
				            If Trim(strVesselID) = "" Then
                                Response.Write("<input type='checkbox' name='chkIncludeSailedVessel' id='chkchkIncludeSailedVessel' value='1' onclick='OnCheckIncludeSailedVessel(1)' " & Iif(blnIncludeSailedVessel," checked ","") & " />")
                                Response.Write("&nbsp;<a class='questext' href='javascript:OnCheckIncludeSailedVessel(0)'>Include Sailed-out Vessel</a>")
				            End If
				        %>
				    </td>
				     <td noWrap align='left' colspan="2">&nbsp;
                        <%
						      Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
						      Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
						      If intTotalPages > 1 And intSelectedPage > 0 Then
						          Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
						      End If
						      If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
						          Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
						      End If

						      Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
						      Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						%>  
                        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
					    <input type="button" id="btnLinkAWB" name="btnLinkAWB"  style="width:0px; height: 0px; visibility:hidden" runat="Server" />     
				        &nbsp;&nbsp;
				    </td>
				    <td noWrap align='right' colspan="2">&nbsp;
					    <%
					        ' If CommonFxn.User.ContactType = 0 Then
					        If Trim(strVesselID) = "" And CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then          ' Add Vessel
					            Response.Write("<input id='btnAddVessel' class='InputButtonBorder XXSmall' style='width:120px;height: 20px' onclick='AddVessel()' type='button' value='Add a New Vessel' name='btnAddVessel' />")
					        ElseIf Trim(strVesselID) <> "" And CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011") Then     ' Add AWB / BL
					            Response.Write("<input id='btnAddAWB' class='InputButtonBorder XXSmall' style='width:140px;height: 20px' onclick='AddAWBBL()' type='button' value='Add a New AWB/BL' name='btnAddAWB' />")
					        End If
					        ' End If
					    %>
					    &nbsp;
				    </td>
			    </tr>
			  </table>
			  
			  <%FillGrid%>
              
		    <input type='hidden' id = 'hdAWBID'  name='hdAWBID' value='' />
              <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="False" 
                OnEscPressedClose="True" ControlBox="false">
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->
		</form>
	</body>
</html>
