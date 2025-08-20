<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MaterialStkMonitering" CodeFile="MaterialStkMonitering.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMaterialStkMonitering" runat="server">
		<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
		<script type="text/javascript" language="javascript">

		function SelectPO(id,no,param) 
			{
				if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.hdPOID != null)
				    {
				        window.opener.document.Form1.txtFedPONo2.value = no;
				        window.opener.document.Form1.hdPOID.value = id;
				        window.opener.document.Form1.txtFedPONo2.focus();
				    }
				window.close();
			}
		
		function selectme(param) 
			{
				if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.hdAddPOItemID != null)
				    {
				        window.opener.document.Form1.hdRefresh.value='1';
				        window.opener.document.Form1.hdAddPOItemID.value = param;
				        if(window.opener.document.Form1.btnSubmit != null) window.opener.document.Form1.btnSubmit.click();
				    }
				window.close();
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
             		case 'LR' :     // LR
            				 window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/SubTeamEntry.aspx?OptionId=<%=strOptionID%>&TeamType=02&pRowID=" + jRowID + "&Mode=2&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;						
            		case 'BPO':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				    break;	           	
            		case 'POI':
            				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=301015000&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				    break;	           	
            		case 'CAL':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID=301016000&POItemRowID="+jRowID+"");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;

    	    }

	function pload()
		{
                InitJS('MaterialStkMonitering', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');

                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(760, 600, true);" & vbNewLine)
	                End If
                %>
		}
		
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
          <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table cellspacing="0" cellpadding="2" width="100%" border="0">
				<tr class="GroupHead" height='22'>
					<td align="left" colspan="2">&nbsp;PO Details&nbsp;</td>
					<td align="right" colspan="4">
						<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnHome" />
					</td>
				</tr>

				<!----- Customer ----------------------->
				<tr>
    				<td width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;Customer&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questext2" valign="middle">
				        <% 
				            If Trim(dtPoHdr.Rows(0).Item("CustomerID")) = "" Then
				                Response.Write("Any Customer")
				            Else
    				            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtPoHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtPoHdr.rows(0).Item("Customer") & "</a>&nbsp;")
    				        End If
	       		        %>
					</td>
    				<td width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;PO NO&nbsp;</td>
					<td  width="24%"class="BorderRight BorderBottom questext2 Bold" valign="middle">
				        <% 
				            If Trim(dtPoHdr.Rows(0).Item("PONO")) = "" Then
				                Response.Write("New PO")
				            Else
				                Response.Write("" & dtPoHdr.Rows(0).Item("PONO") & "&nbsp;")
				            End If
	       		        %>
					</td>
    				<td width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;Temp PO&nbsp;</td>
					<td  width="24%"class="BorderRight BorderBottom questext2 Bold" valign="middle">
				        <% 
				            Response.Write("" & dtPoHdr.Rows(0).Item("TempPO") & "&nbsp;")
	       		        %>
					</td>
				</tr>
			
				<!----- Vendor, L R ----------------------->
				<tr>
				<td width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;Vendor&nbsp;</td>
					<td  width="38%"class="BorderRight BorderBottom questext2" valign="middle">
				        <% 
				            If Trim(dtPoHdr.Rows(0).Item("VendorID")) = "" Then
				                Response.Write("Any Vendor")
				            Else
				                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtPoHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtPoHdr.Rows(0).Item("Vendor") & "</a>&nbsp;")
    				        End If
	       		        %>
					</td>
					<td width="2%" class="BorderRight BorderBottom questext2" valign="middle" nowrap>&nbsp;Po Date&nbsp;</td>
                    <td  width="24%"  class="BorderRight BorderBottom questext2 Bold" valign="middle">
					
					    <%
					        Response.Write("" & CommonFxn.DateCheck.DateToString(dtPoHdr.Rows(0).Item("PODate"), intDtFormat, True) & "&nbsp;")
					    %>
					</td>
                    <td  width="24%" colspan='2' class="BorderRight BorderBottom questext2 Bold" valign="middle">
					
					</td>
				</tr>
                <tr>
                <td  colspan='6' width="38%"class="BorderRight BorderBottom questext2" valign="middle" >
				        <br />
					</td>
                </tr>

				<!----- Search, ----------------------------------->
				<tr>
					<td width="2%" class="BorderLeft BorderRight BorderBottom questext2" valign="middle">&nbsp;Search&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom" valign="middle" >
						<input id="txtSearch" class='InputBorder' style="WIDTH: 160px" type="text" name="txtSearch" runat="server" /> 
						<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" class="InputButtonBorder XXSmall" runat="server"/>
				       <%-- <%
				            strValue = "jsOpenReport(" & Chr(34) & "026" & Iif(Trim(strInvoiceID)="","ALL","") & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
				                & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
				                & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
				                & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & BtnSearchGo.ClientID & Chr(34) & ")"
				            Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
				               & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & strValue & "' />")
				            %>--%>
					</td>
					<td nowrap width="60%" class="BorderRight BorderBottom questext2" colspan='4' valign="middle" >&nbsp;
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
					    &nbsp; 
					</td>
				</tr>
			</table>
			<%
			    FillGrid()
			    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
			    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
			%>

             <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="False" OnEscPressedClose="True" ControlBox="false">
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->
		</form>
		
	</body>
</html>
