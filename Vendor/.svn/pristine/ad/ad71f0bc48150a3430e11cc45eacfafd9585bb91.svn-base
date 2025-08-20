<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.RequisitionEntry" CodeFile="RequisitionEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMatEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <!-- Changes made by Mohit ---------->
     <script type="text/javascript" language="javascript">
         function OpenRawMatHelp(optionID, txtText, txtID, sItemTypeID, sItemCatgID, strPRowID) {
             var sURL, sParam, sSearchOn;
             sSearchOn = strPRowID != '' ? "Mat.pRowID<>\'" + strPRowID + "\'" : '';
             sParam = "OptionID=301068000&IdField=" + txtID + "&TextField=" + txtText + "&ItemTypeID=" + sItemTypeID + "&ItemCatgID=" + sItemCatgID + "&SearchOn=" + sSearchOn + "&intmode=2&NAVMode=6";
             OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
         }
         function RawMaterial_OnHelpSelected() {
             var sID, aVal;
             sID = GetValueByID('hdRawMatID');
             aVal = sID.split('|');
             SetValueByID('hdRawMatID', '', allTrim(aVal[0]));
         }
         function PrintDOC(jDocID, jMode, jModule) {

             switch (jMode) {
                 case 0:
                     window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&rptType=" + jDocID + "&OpenMode=1");
                     break;
                 case 1:
                     window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strpRowID%>&module=" + jModule + "&rptType=" + jDocID + "");
                     break;
                 default:
                     window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&rptType=" + jDocID + "");
             }
             return false;
         }

     </script>
     <!--------------------------------->
     
		<form id="Form1" method="post" runat="server" onsubmit="return callsubmit()">
	<%	    If Not dtReqHdr Is Nothing Then
	        If dtReqHdr.Rows.Count > 0 Then%>
			<table cellspacing="0" cellpadding="1" border="0" width="100%">
			<!------------- Top Band----------------------------->
				<tr class="GroupHead" height="22">
					<td width="90%" nowrap align ="left"  colspan="5">
                    Requisition Entry						
					</td>
					<td width="10%" nowrap align="right">
						<input id="BtnClose"  class="InputTopButton" onclick="javascript:CloseME()" type="button" value="Exit" name="BtnClose">
					</td>
				</tr>
				<tr height='25px'>
					<td align="left" colspan="3" width="70%" valign="middle" class="BorderLeft BorderBottom questext2">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="true" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td noWrap colspan="3" width="30%" align="right" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;
						<%'if intmode > 0 then%>
						<input type="submit" class="InputButtonBorder XXSmall" id="btnUpdate" value='Update' style='width:60px; height:20px; margin-right: 4px;' runat="server" name="btnUpdate" TabIndex='48' />
                        <input type="submit" class="InputButtonBorder XXSmall" id="btnApprove" value='Approve' onclick="javascript:return confirm('Are you sure to Approve this Requisition.');" style='width:60px; height:20px; margin-right: 4px;' runat="server" name="btnApprove" TabIndex='48' />
                        <input type="submit" class="InputButtonBorder XXSmall" id="btnCancel" value='Cancel' onclick="javascript:return confirm('Are you sure to Cancel this Requisition.');" style='width:60px; height:20px; margin-right: 4px;' runat="server" name="btnCancel" TabIndex='48' />
                        <input type="submit" class="InputButtonBorder XXSmall" id="btnPrint" value='Print' style='width:60px; height:20px; margin-right: 4px;' runat="server" name="btnPrint" TabIndex='48' onclick="javascript:return PrintDOC('RQSNENT',0,'PRD')" />
							
						<%'end if%>
					</td>
				</tr>
				<tr>
					<td nowrap width="10%" align="left" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Requisition No</td>
					<td nowrap width="20%" align="left" class="BorderRight BorderBottom questext2">
                        <%
                            If CommonFxn.CodeGenerationLogic.IsFeedable("94") Then
                                Response.Write("<input class='InputNoBorder' type='text' id='ReqNo' name='ReqNo' " & IIf((intMode > 0), "", "readonly") & " value='" & dtReqHdr.Rows(0).Item("ReqNo") & "' />")
                            Else
                                Response.Write("<input class='InputNoBorder questext2 Bold' readonly type='text' id='ReqNo' name='ReqNo' value='" & FrontObject.removeZeros(dtReqHdr.Rows(0).Item("ReqNo"), 2) & "' />")
                            End If
                        %>
                    </td>
                     <td noWrap width='10%' class="BorderRight BorderBottom questext2">
    				    Date
                    </td>
				    <td nowrap width='20%' align="left" class="BorderRight BorderBottom questext2">
                        <% 
                            'Response.Write("<input class='InputNoBorder questext2 Bold' readonly type='text' id='ReqNo' name='ReqNo' value='" & Convert.ToDateTime(dtReqHdr.Rows(0).Item("recAddDt")).ToString("dd-MMM-yyyy") & "'/>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtReqDate", "hdReqDate", CommonFxn.DateCheck.DateToString(dtReqHdr.Rows(0).Item("ReqDate")), , intMode > 0, True))
				        %>
                    </td>
                    <td width='10%' class="BorderRight BorderBottom questext2">
    				    Status
                    </td>
				    <td nowrap width='20%' align="left" class="BorderRight BorderBottom questext2">		                
                        <% 
		                    Response.Write("<input class='InputNoBorder questext2 Bold' readonly type='text' id='txtStatus' name='txtStatus' value='" & dtReqHdr.Rows(0).Item("StatusDescr") & "'/>")
				        %>
				    </td>                    
				</tr>
				<%If Trim(dtReqHdr.Rows(0)("ApprovedBy")) <> "" Then%>
                <tr height="24px">
					<td nowrap width="10%" align="left" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Approved By</td>
					<td nowrap width="20%" align="left" class="BorderRight BorderBottom questext2">
                        <%Response.Write(dtReqHdr.Rows(0).Item("ApprovedBy"))%>
                    </td>
                     <td noWrap width='10%' class="BorderRight BorderBottom questext2">
    				    Approved On
                    </td>
				    <td nowrap width='20%' align="left" class="BorderRight BorderBottom questext2">                        
                        <%Response.Write(Convert.ToDateTime(dtReqHdr.Rows(0).Item("ApprovedOn")).ToString("dd-MMM-yyyy"))%>
                    </td>
                    <td width='10%' class="BorderRight BorderBottom questext2">    				    
                    </td>
				    <td nowrap width='20%' align="left" class="BorderRight BorderBottom questext2">                       
				    </td>                    
				</tr>
                <%end if %>
				<tr> 
                <td nowrap valign="top" class="BorderLeft BorderRight BorderBottom questext2">&nbsp;Remarks&nbsp;</td>
					<td nowrap align="left" class="BorderRight BorderBottom questext2" colspan='6'>
						<textarea id='Remarks' <%=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Enter Remark") %> name='Remarks' rows='4' style='width:98%; margin:10px;' onblur='javascript:CheckTextAreaLength(this,2000)' <%=iif(intmode=0," readOnly ", "")%>><%=dtReqHdr.Rows(0).Item("Remarks")%></textarea>
					</td>
				</tr>
				<tr>
				  	<td colspan="6" class='FourPX'>&nbsp;</td>
				</tr>	
				</table>		
			
            <!--================ Item List====================================================-->
                <%  
                    DisplayItemList()
                    
                    ' === Footer ========================================================================================
                    Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                    Response.Write("<tr>")
                    Response.Write("<td colspan='5' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
                    Response.Write("<td nowrap align='Right' class='BorderPageBottom silver XXSmall' height='20'>&nbsp;")
                    Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                         & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                         & " href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a>")
                    Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                    Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")

                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                    Response.Write("<tr>")
                    Response.Write("<td colspan='6'>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    Response.Write("</table>")
                    ' ===================================================================================================
                %>
             <!--============================================================================================-->
    			<input type="hidden" id="hdpRowID" name="hdpRowID"  value="<%=strpRowID%>" />     			
                
			<!--------------------------------------------------->
        <%End If%>
    	<% End If %>
          <!-- Add Calender -->
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"  UseEmbeddedVisualStyles="true"  CultureInfo="en-US"  ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>
            <!------------------>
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
    <!-- -------------------------------------------------------------------------- -->
    <%
        Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' /> ")
        Response.Write("<input type='text' style='height:0px;width:0px;' id='hdItemText' onfocus='javascript:AddFromItem()' name='hdItemText' /> ")
        Response.Write("<input type='text' style='height:0px;width:0px;' id='hdMatText' onfocus='javascript:AddFromMaterial()' name='hdMatText' /> ")
        Response.Write("<input type='hidden' name='hdRequisition_Save' id='hdRequisition_Save' />")
        Response.Write("<input type='hidden' id='hdRefID' name='hdRefID' /> ")
        Response.Write("<input type='text' id='txtRef' name='txtRef' style='height:0px; width:0px;' value='' onfocus='javascript:AddSelectedRef()' /> ")
        %>
		</form>
	</body>
</html>