<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Project.master" Inherits="BuyerEaseBH.InspectionEntryX" CodeFile="InspectionEntryX.aspx.vb" %>
<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
<link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
<meta http-equiv="X-UA-Compatible" content="IE=9" />

        <table cellpadding="1" cellspacing="0" width="100%" border="0">
		    <tr class='GroupHead' height='22'>
					<td  nowrap id ="tdTopHeader" name = "tdTopHeader" runat ="server" align="left" colspan="5" class = "GroupHead"></td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:CloseME()"/>&nbsp;
					</td>
				</tr>

            <tr height='26'>
					<td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
					<td align="right" colspan="4" class="BorderRight BorderBottom" nowrap>
					        <table cellpadding="0" cellspacing="2" width="100%" border="0">
                                <tr>
					                <td nowrap align="right">&nbsp;
                                    <%
                                        If btnSave.Visible = True Then
                                            Response.Write("<input type='button' name='btnJSUpdate' id='btnJSUpdate' value='Update' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick='callSubmit()' />")
                                        End If
                                     %>
                                        <input type="button" name="btnSave" id="btnSave" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 0px; HEIGHT: 0px; display:none " />
                                        <input type="submit" name="btnRework" id="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" />
                                        <input type="submit" name="btnDelete" id="btnDelete" value="Delete" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" />
                                        <input type="submit" name='btnQAApproval' id='btnQAApproval' value='Approve' runat="server" class='InputButtonBorder XXSmall' style='WIDTH: 80px; HEIGHT: 20px' />
                                        <input type="button" name='btnPrint' id='btnPrint' value='Print' runat="server" class='InputButtonBorder XXSmall' style='WIDTH: 80px; HEIGHT: 20px' />
                                        <input type="button" name='btnPdf' id='btnPdf' value='PDF' runat="server" class='InputButtonBorder XXSmall' style='WIDTH: 80px; HEIGHT: 20px' />
                                     </td>	
                                </tr>
					        </table>
				</td>
			</tr>

    		<!--========== QR Inspection Header ==========================================================================-->
			<!-----Customer, Inspection date , & inspection level----------------------->
			<tr>
				    <td width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle" nowrap>
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "91", "01") & Chr(34) & ")' class='questions'>" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "Company", "Customer") & "</a>&nbsp;")
				        %>
				    </td>
					<td  width="28%"class="BorderRight BorderBottom">
                         <% 
                             Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' />")
                             If Val(dtHdr.Rows(0).Item("POType")) > 50 Then
                                 Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
                             Else
                                 Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Customer") & "</a>")
                             End If
					    %>
					</td>
					<td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;Date&nbsp;</td> 
					<td width="38%">
						<%
						    Response.Write(FrontObject.GetC1DateTextHTML("txtInspectionDate", "hdInspectionDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
						%>
					</td>	
					<td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions'>Inspection Level</a>&nbsp;")
				        %>
					</td>
					<td width="28%" class="BorderRight BorderBottom" >
				        <asp:DropDownList id="cboInspectionLvl" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>

			<!-----Vendor , Vendor Address, & Quality Defect(Minor) ----------------------->
			<tr>
    				<td width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle" nowrap>
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ASS" & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30, "91", "02") & Chr(34) & ")' class='questions'>" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30, "Company", "Vendor") & "</a>&nbsp;")
				        %>
				    </td>
					<td  width="28%"class="BorderRight BorderBottom">
                        <%
                            Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
                            If Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30 Then
                                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
                            Else
                                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Vendor") & "</a>&nbsp;")
                            End If
					    %>
					</td>
					<td width="2%" class="BorderRight BorderBottom" valign="middle" nowrap>&nbsp;Location&nbsp;</td>
					<td width="38%"class="BorderRight BorderBottom">
                        <asp:DropDownList id="cboVendorAddress" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>                        
					</td>
                    <td width="2%" class="BorderRight BorderBottom" valign="middle" nowrap>
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>Quality Level</a>&nbsp;<sup>Major</sup>&nbsp;")
				        %>
					</td>
					<td  width="28%"class="BorderRight BorderBottom">
						<asp:DropDownList id="cboQLMajor" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>

			<!-----QR, Vendor Rep, &  Quality Level (Minor) ----------------------->
			<tr>
					<td width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "TEAM" & Chr(34) & ", " & Chr(34) & "03" & Chr(34) & ")' class='questions'>Q R</a>&nbsp;")
				        %>
					</td>
					<td width="28%" class="BorderRight BorderBottom" >
					       <a href="javascript:jsCallMasterForm('QR', '<%=dtHdr.Rows(0).Item("QRID") %>')" class="AncHomePage"><%=dtHdr.Rows(0).Item("QR")%>&nbsp;</a>
            		</td>
            		<td nowrap width="2%" class="BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<%=Iif(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 20,"Factory Rep","Vendor Rep")%>&nbsp;</td> 
					<td width="38%" class="BorderRight BorderBottom">
                	    <%Response.Write("<input id='txtVenContact' name='txtVenContact' type='text' value='" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "&#39;") & "' " & IIf(intMode > 0, " ", " readOnly ") & " maxlength='100' class='InputNoBorder questext2' style='width:98%' >")%>
					</td>

					<td width="2%" class="BorderRight BorderBottom" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>Quality Level</a>&nbsp;<sup>Minor</sup>&nbsp;")
				        %>
					</td> 
					<td width="28%" class="BorderRight BorderBottom">
						<asp:DropDownList id="cboQLMinor" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>	

			<!----- Inspector, Activity, &  Status ----------------------->
            <tr>
			        <td width="2%" class="BorderLeft BorderRight BorderBottom" valign="middle">&nbsp;Inspector&nbsp;</td>
					<td width="28%" class="BorderRight BorderBottom" >					
                	<asp:DropDownList id="cboInspectorId" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
            		</td>
					<td nowrap width="2%" class="BorderRight BorderBottom" valign="middle">&nbsp;Activity&nbsp;</td>
					<td width="38%" class="BorderRight BorderBottom questext" >&nbsp;
					    <%
					        Response.Write(Trim(dtHdr.Rows(0).Item("Activity")))
				        %>
					</td>

					<td width="2%" class="BorderRight BorderBottom" width="2%" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & ", " & Chr(34) & "505" & Chr(34) & ")' class='questions'>Type of Inspection</a>&nbsp;")
				        %>
					</td> 
					<td width="28%" class="BorderRight BorderBottom">
					   <asp:DropDownList id="cboTypeInspection" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>

			<!----- PO QA, Reason, Inspection Plan ---->
        	<tr>
			        <td nowrap width="2%" class="BorderLeft BorderRight BorderBottom"  valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "360" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>PO QA Status</a>&nbsp;")
				        %>
					</td>
					<td width="28%" class="BorderRight BorderBottom" >					
                	    <asp:DropDownList id="cboPOQAStatus" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
            		</td>
					<td nowrap width="2%" class="BorderRight BorderBottom">&nbsp;
            	    <%
            	        If dtHdr.Rows(0).Item("Count") <> 0 Then
            	            Response.Write("<img style='CURSOR: pointer' alt='Status Change History' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_wwwfolder.gif" & "' onclick='jsCallHistory(" & Chr(34) & "21" & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", " & Chr(34) & "ST" & Chr(34) & ")' />")
            	        End If
            	    %>	
					</td>
					<td class="BorderRight BorderBottom questext">&nbsp;
					<%
					    Response.Write(Trim(dtHdr.Rows(0).Item("POQAStatusReason")))
					%>
					&nbsp;</td>
					<td width="2%" class="BorderRight BorderBottom" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & ", " & Chr(34) & "510" & Chr(34) & ")' class='questions'>Inspection Plan</a>&nbsp;")
				        %>
					</td> 
					<td width="28%" class="BorderRight BorderBottom">
						<asp:DropDownList id="cboInspetionPlan" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>

			<!----- PO-Status, Po No, Sample Plan ----->
        	<tr>
			        <td width="2%" class="BorderLeft BorderRight BorderBottom"  nowrap valign="middle">&nbsp;Status&nbsp;</td>
					<td width="28%" class="BorderRight BorderBottom" >					
                	    <asp:DropDownList id="cboStatus" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
            		</td>
					<td nowrap width="2%" class="BorderRight BorderBottom">&nbsp;PO NO.&nbsp;</td>
					<td class="BorderRight BorderBottom questext2">
					<%
					    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("POID")) & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='AncHomePage'>")
					    Response.Write(IIf(Trim(dtHdr.Rows(0).Item("BuyerPONo")) = "", Trim(dtHdr.Rows(0).Item("PONo")), Trim(dtHdr.Rows(0).Item("BuyerPONo"))))
					    Response.Write("</a>")
					    strQry = IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 65, "Closed", IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 50, "Cancel", IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 70, "Approved", IIf(Val(dtHdr.Rows(0).Item("POStatus")) = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending to Approve", "")))))
					    If Trim(strQry) <> "" Then
					        Response.Write("&nbsp;<sup>" & strQry & "</sup>&nbsp;")
					    End If

					%>
					&nbsp;</td>
					<td width="2%" class="BorderRight BorderBottom" valign="middle">
				        <%
				            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & ", " & Chr(34) & "515" & Chr(34) & ")' class='questions'>Sample Plan</a>&nbsp;")
				        %>
					</td> 
					<td width="28%" class="BorderRight BorderBottom">
						<asp:DropDownList id="cboSamplePlan" runat="server" Height="22" Width="100%" Font-Size="X-Small" ></asp:DropDownList>
					</td>
				</tr>
			<tr><td colspan='6' class="FourPX">&nbsp;</td></tr>	

			<tr bgcolor='lightyellow'><td align='center' valign='middle' colspan='6'>
                    <%
                Dim blnCompliant As Boolean
                blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("VendorID"))
                        Response.Write("<a href='javascript:jsCallCompliance(" & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ")' class='" & IIf(blnCompliant, "questions", "ErrorMessage Bold") & "'>")
                Response.Write("Compliance: <span class='SmallCaps'>" & Iif(blnCompliant, "Pass", "Fail") & "</span></a>")

                Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='javascript:jsCallMoreDetails(" & Chr(34) & "71" & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", " & Chr(34) & intMode & Chr(34) & " , " & Chr(34) & "Inspection No." & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & ")' class='questions'>Observations</a>")
                Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
                Dim strCommText, strCommStyle As String
                strCommText = "" : strCommStyle = ""
                strCommText = POFxn.GetCommentText("71", Trim(dtHdr.Rows(0).Item("pRowID")), strCommStyle, CommonFxn.User.ID, False)
                        Response.Write("<a href='javascript:jsCallComments(" & Chr(34) & "71" & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", " & Chr(34) & intMode & Chr(34) & " , " & Chr(34) & "Inspection No." & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & ")' class='" & strCommStyle & "'>" & strCommText & "</a>")

                Response.Write("<span class='questions XXSmall'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='javascript:jsCallEnclosures(" & Chr(34) & "71" & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", " & Chr(34) & intMode & Chr(34) & " , " & Chr(34) & "Inspection No." & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & ")' class='questions" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
                Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")
		            %>
                </td></tr>	
			<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
			<!--===============================================================================================-->	
	</table>
	    <%  
	        DisplayPOItemDetails()
	        DisplayInspectionReportComments()
        %>

   	    <table cellpadding="0" cellspacing="0" width="100%" border="0">
		        <tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>
		        <tr>
			        <td class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;
                            </td>
			        <td class="BorderPageBottom silver XXSmall Italic" align="right">
				        <% Response.Write("All dates are in dd/MMM/yyyy Format&nbsp;</font> ")%>
			        </td>
		        </tr>
	        </table>	

        <input type='hidden' name='hdRowID' id='hdRowID' value='<%=strpRowID%>' />
        <input type="hidden" name="hdSave" id="hdSave" />
        <input name="hdRefresh" id="hdRefresh" type="hidden" />
        <input type="hidden" name="hdOpenWindow" id="hdOpenWindow" value='2' />
        <input type="hidden" name="hdPOQAStatusID" id="hdPOQAStatusID" value="<%=dtHdr.Rows(0).Item("POQAStatusID") %>" />
        <input type="hidden" id="hdChangeReason" name="hdChangeReason" value="<%=dtHdr.Rows(0).Item("POQAStatusChangeID") & "|" & FrontObject.FixURL(dtHdr.Rows(0).Item("POQAStatusChangeDescr"), False) %>" />
        <%
            Response.Write("<input type='button' id='btnRefreshFromChild' name='btnRefreshFromChild' style='visibility: hidden' onclick=SetAttributeByID('" & btnSave.ClientID & "','','click','') />")
        %>
</asp:Content>


