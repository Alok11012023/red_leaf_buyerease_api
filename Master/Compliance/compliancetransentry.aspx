<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ComplianceTransEntry" CodeFile="ComplianceTransEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head id="Head1" runat ="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
    </head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div id="Div1" runat ="server" >
    <script type="text/javascript" language="javascript">

    function PromptForReauditDate()
        {
            var jDate1, oSpn;
		    jDate1 = StringToDateV5(document.Form1.txtDate.value, 0);
		    jDate1 = new Date(getInteger(jDate1.getFullYear()+1), jDate1.getMonth(), jDate1.getDate());
		    document.Form1.txtReauditDate.value = DateToStringV5(jDate1, 0);
		    
            oSpn = GetValueObj('spnReauditDateCaption');
            if(oSpn != null) { oSpn.style.display = ''; oSpn.style.color = 'red'; }
            oSpn = GetValueObj('spnReauditDateValue');
            if(oSpn != null) { oSpn.style.display = ''; oSpn.style.color = 'red'; }
            document.Form1.txtReauditDate.focus();
            ShowC1Calendar('img_txtReauditDate', 'txtReauditDate', 'dd-MMM-yyyy');
		}
    function ApproveClick()
        {
            if (CallSubmit(1)) document.Form1.btnApprove.click();
        }  
	function CallSubmit(jStatus)					
		{
            if(IsBlank(document.Form1.txtDate.value) ) 
                {
	                alert('Please specify Date of Audit!');
	                document.Form1.txtDate.focus();
	                return false;
                }
            if(jStatus == 1 && IsBlank(document.Form1.txtReauditDate.value) ) 
                {
	                alert('Please specify Re-Audit Date!');
	                document.Form1.txtReauditDate.focus();
	                return false;
                }

            if(!VerifyIfComplianceExist()) return false;

            return true;
		}	
	function VerifyIfComplianceExist()
	    {
            if(!IsBlank('<%=Trim(strpRowID)%>')) return true;
         
            var jComplianceStatus;
            jComplianceStatus = ComplianceTransEntry.VerifyIfComplianceExist('<%=Trim(dtHdr.rows(0).item("VendorID")) %>', document.Form1.cboCompliance.value, document.Form1.cboCustomer.value).value;
            if(IsBlank(jComplianceStatus) || confirm(jComplianceStatus)) return true;
	        return false;
		}	
    function CallOtherAuditReport()
        {
            var jOtherReport, jVendID, jVendNm, jComplianceID, jComplianceNm, jCustID, jCustNm;
            <%
                Response.Write("jVendID = '" & Trim(dtHdr.rows(0).item("VendorID")) & "';" & vbNewLine)
                Response.Write("jVendNm = '" & Replace(Trim(dtHdr.rows(0).item("VendorName")),"'","&#39;") & "';" & vbNewLine)
                If Trim(strpRowID) = "" Then
                    Response.Write("jComplianceID = document.Form1.cboCompliance.value;" & vbNewLine)
                    Response.Write("jComplianceNm = strTrans(document.Form1.cboCompliance.children(document.Form1.cboCompliance.selectedIndex).text," & Chr(34) & "'" & Chr(34) & "," & Chr(34) & "&#39;" & Chr(34) & ");" & vbNewLine)
                    Response.Write("jCustID = document.Form1.cboCustomer.value;" & vbNewLine)
                    Response.Write("jCustNm = strTrans(document.Form1.cboCustomer.children(document.Form1.cboCustomer.selectedIndex).text," & Chr(34) & "'" & Chr(34) & "," & Chr(34) & "&#39;" & Chr(34) & ");" & vbNewLine)
                Else
                    Response.Write("jComplianceID = '" & Trim(cboCompliance.SelectedValue) & "';" & vbNewLine)
                    Response.Write("jComplianceNm = '" & Replace(Trim(cboCompliance.SelectedItem.Text),"'","&#39;") & "';" & vbNewLine)
                    Response.Write("jCustID = '" & Trim(cboCustomer.SelectedValue) & "';" & vbNewLine)
                    Response.Write("jCustNm = '" & Replace(Trim(cboCustomer.SelectedItem.Text),"'","&#39;") & "';" & vbNewLine)
                End If
            %>
            var jOtherReport = "../../Reports/DtToHtml.aspx?ParamInfo=127&OptionID=401046000"
                +"&setDefValue=127||||||||||||||||||||||||0||99|||||||||||||||||||||||||||||||||||||||||||||||||||||||"+jCustID+"|"+jVendID+"||"+jComplianceID+"||"
                +"&SetText="+jCustNm+"|"+jVendNm+"||"+jComplianceNm+"||"
                +"&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=1"
            window.open(jOtherReport);
		}    
	function NodeClicked(jpRowID, jComRowID, jMode)
	    {
	        window.open("ComplianceTransQues.aspx?OptionID=<%=strOptionID%>&HdrID=<%=strpRowID%>&SectionID="+jpRowID+"&ComHdrID="+jComRowID+"&Mode="+jMode);
	    }	
	function CallAuditorHelp()
        {   
			window.open("../../helps/HelpForm.aspx?HelpNo=19&IdField=hdAuditorID&TextField=txtAuditor&TextAlso=T&searchon=","_blank","toolbars=no, scrollbars, status=no, width=350, height=360");
        }    
	 
	function OpenDetails(jType, jID)
	    {
	        if(jType == 'COM')  //Compliance
	            {
	               window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceSetup.aspx?OptionId=301084000&pRowID=<%=cboCompliance.SelectedValue%>&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars"); 
	            } 
	        else if(jType == 'VEN')  //Vendor profile
	            {
	                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
	            }
	        else if(jType == 'CUS')  //Customer
	            {
	                if(IsBlank(jID)) window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
	                    else window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
	            }
	        else if(jType == 'USM')  //UserMst Nav
	            {
	                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserMaster.aspx?OptionID=301083000","_blank","toolbar=no, status=yes, scrollbars");
	            }
	        else if(jType == 'UPR')  //User Profile
	            {
	                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserEntry.aspx?OptionID=301083000&UserID="+jID,"_blank","toolbars=no, scrollbars, status");
	            }            
	    }
	
	function CallMoreDetails()
        {
            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/UDPs/UDPEntry.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=72&ContextString=<%=Replace(Trim(cboCompliance.SelectedItem.Text),"&","%26")%>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
        }
    function PrintDOC(jDocID, jMode)
	{ 
        if(IsBlank("<%=strpRowID%>")) retrn;
        switch (jMode)
        {
            case 1:
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strpRowID%>&module=COMPLIANCE&rptType="+jDocID+"");
                break;
            case 2:
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ExcelReport.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&module=COMPLIANCE&rptType="+jDocID+"");
                break;
            default:        // case 0:
		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&module=COMPLIANCE&rptType="+jDocID+"");
                break;
        }
	}
  
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
		<asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
		<table width="100%" cellspacing="0" cellpadding="2" border="0">
				<tr class="GroupHead">
					<td noWrap align="left" colspan="3" height="22">&nbsp;Audit Work-sheet&nbsp;</td>
					<td valign="middle" noWrap align="right">&nbsp;
							<%if intOpenMode <> 1 then%>
								<input id="btnbck" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnbck" />
							<%End if%>
						&nbsp;
					</td>
				</tr>
				<tr>
				    <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				    <td nowrap colspan="2" align="right" valign="top" class="BorderBottom BorderRight">&nbsp;
			            <input id='btnUpdate' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' runat="server" type="submit" value='Update' name='btnUpdate' TabIndex='20' />
			            <input type="button" name="btnCopy" id="btnCopy" value="Save As" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='21'/>
			            <%if btnApprove.Visible Then %>
		                     <input id='btnClientApprove' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type="button" value='Approve...' name='btnClientApprove' onclick="PromptForReauditDate()" TabIndex='22' />
		                <%End if %>
		                <input id='btnRework' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' runat="server" type="submit" value='Rework' name='btnRework' TabIndex='23' />
		                &nbsp;
					</td>
				</tr>

    			<!--Header------------------------------------------------->
				<tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="1%">
					    <%
					        Response.Write("&nbsp;<a class='questext' href='javascript:OpenDetails(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & strVendorID & Chr(34) & ")'>Vendor</a>&nbsp;")
					    %>
				    </td>
					<td nowrap class=" BorderBottom BorderRight questext2 Bold" width="79%">
					    <%Response.Write(Trim(dtHdr.rows(0).item("VendorName")) )%>
					    &nbsp;
					</td>
					<td nowrap class="BorderRight BorderBottom questext2" width="1%">&nbsp;Audit No.&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom questext2 Bold" width="19%">                          
					   <% 
					       Response.Write(Iif(Trim(strpRowID)="","New",FrontObject.removeZeros(strpRowID,3)))
					   %>
					</td>
				</tr>

			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="1%">
    					&nbsp;<a class='questext' href='javascript:OpenDetails("COM")'>Compliance</a>&nbsp;
				    </td>
					<td nowrap class=" BorderBottom BorderRight questext2" width="79%">
					    <%If cboCompliance.Visible Then%>
					        <asp:dropdownlist id="cboCompliance" runat="server" CssClass="questext2 Bold" Height="22" Width="100%" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
					    <%Else%>
					            <%Response.Write(cboCompliance.SelectedItem.Text)%>
					    <%End If%>
					</td>
					<td nowrap class="BorderRight BorderBottom questext2" width="1%">&nbsp;Audit Date&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom questext2" width="19%">                          
					   <% 
					       Response.Write(FrontObject.GetC1DateTextHTML("txtDate", "hdDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AuditDate")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
					   %>
					</td>
			    </tr>
			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom questext2" width="1%">&nbsp;Location&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight questext2" width="79%">
					    <%If cboLocation.Visible Then%>
					        <asp:dropdownlist id="cboLocation" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="4"></asp:dropdownlist>
					    <%Else%>
					            <%Response.Write(cboLocation.SelectedItem.Text)%>
					    <%End If%>
					</td>
					
					<td nowrap class="BorderRight BorderBottom" width="1%">
                        &nbsp;<a class='questext' href='javascript:OpenDetails("USM")'>Auditor</a>&nbsp;
					</td>
					<td nowrap class=" BorderBottom BorderRight questext2" width="19%">                    
						<%
						    Response.Write("<input id='txtAuditor' name='txtAuditor' type='text' onclick='javascript:OpenDetails(" & Chr(34) & "UPR" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("AuditorID") & Chr(34) & ")' value='" & Replace(Trim(dtHdr.Rows(0).Item("AuditorName")), "'", "&#39;") & "' readonly  class='InputNoBorder questext2 Bold' style='width:100px; CURSOR: pointer' TabIndex='6' />")
						    If intMode <> 0 Then
						        Response.Write("<IMG style='CURSOR: pointer' onclick='CallAuditorHelp()' alt='Click here to select Auditor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='7'>")
						    End If
						    Response.Write("<input type='hidden' value='" & Trim(dtHdr.Rows(0).Item("AuditorID")) & "' name='hdAuditorID' id='hdAuditorID'> ")
						%>
						&nbsp;
					</td>
			    </tr>
			    
			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom questext2" width="1%">&nbsp;Vendor Contact&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight questext2" width="79%">
					    <% 
					        Response.Write("<input id='txtVenContact' name='txtVenContact' type='text' maxLength='100' value='" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "&#39;") & "' " & IIf(intMode > 0 , "", " readonly ") & "  class='InputNoBorder questext2' style='width:100%' TabIndex='7'>")
					    %>
					</td>
					
					<td nowrap class="BorderRight BorderBottom questext2" width="1%">&nbsp;Audit Type&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight" width="19%">                    
						<asp:DropDownList id="cboAuditType" runat="server" CssClass="questext2" Height="22" Width="100%" Font-Size="X-Small" TabIndex="3"></asp:DropDownList>
					    <%
					        If Not cboAuditType.Visible Then 
					            If cboAuditType.Items.Count > 0 Then Response.Write(cboAuditType.SelectedItem.Text) 
					            Response.Write("&nbsp;")
					        End If
					    %>
						&nbsp;
					</td>
			    </tr>
			    			    
			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="1%">
					    <%
					        Response.Write("&nbsp;<a class='questext' href='javascript:OpenDetails(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & cboCustomer.SelectedValue & Chr(34) & ")'>Customer</a>&nbsp;")
					    %>
				    </td>
					<td nowrap class=" BorderBottom BorderRight questext2" width="79%">
					    <%If cboCustomer.Visible Then%>
    						 <asp:dropdownlist id="cboCustomer" CssClass="questext2" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="5"></asp:dropdownlist>
					    <%Else%>
					            <%Response.Write(cboCustomer.SelectedItem.Text)%>
					    <%End If%>
					</td>

					<td nowrap class="BorderRight BorderBottom questext2" width="1%">&nbsp;Grade&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext2" width="19%">
						<%
						    Response.Write("&nbsp;<span style='background-color:" & dtHdr.Rows(0).Item("GradeColor") & "; border-left: gray 1px solid; border-top: gray 1px solid; border-right: silver 1px solid; border-bottom: silver 1px solid;'>&nbsp;&nbsp;&nbsp;&nbsp;</span>")
						    Response.Write("&nbsp;" & dtHdr.Rows(0).Item("GradeAchieved") & "&nbsp;")
						    If blnCanEditMark And intMode > 0 Then
						        Response.Write("<input id='txtMarksObtained' name='txtMarksObtained' type='text' maxLength='6' value='" & Val(dtHdr.Rows(0).Item("MarksObtained")) & "' onblur='checkPercentage(this)' class='InputBorder' style='width:40px; text-align:right' TabIndex='7' />%")
						    Else
						        Response.Write("[" & Format(dtHdr.Rows(0).Item("MarksObtained"),"0.##") & "%]")
						    End If
						%>
						&nbsp;
					</td>
			    </tr>
                <%
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~11")) > 0 Then
                        Response.Write("<tr>")
                        Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottom questext2' width='1%'>&nbsp;In-Time&nbsp;</td>")
                        Response.Write("<td nowrap class=' BorderBottom BorderRight' width='79%'>")
                        Response.Write("<input id='txtInTime' name='txtInTime' type='text' maxLength='5' value='" & Replace(Trim(dtHdr.Rows(0).Item("InTime")), "'", "&#39;") & "' " & IIf(intMode > 0, " onblur='checkTime(this, 0)' ", " readonly ") & "  class='InputNoBorder  questext2' style='width:150px' TabIndex='7' />")
                        Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottom questext2' width='1%'>&nbsp;</td>")
                        Response.Write("<td nowrap class=' BorderBottom BorderRight' width='79%'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;")
                        Response.Write("<span class=' BorderLeft BorderRight' width='1%'>&nbsp;Out-Time&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span>")
					    Response.Write("<input id='txtOutTime' name='txtOutTime' type='text' maxLength='5' value='" & Replace(Trim(dtHdr.Rows(0).Item("OutTime")), "'", "&#39;") & "' " & IIf(intMode > 0 , " onblur='checkTime(this, 0)' ", " readonly ") & "  class='InputNoBorder  questext2' style='width:30%' TabIndex='7' />")
                        Response.Write("</td>")
                        Response.Write("<td nowrap colspan='2' class='BorderRight BorderBottom' >&nbsp;</td>")
                        Response.Write("</tr>")
                    End If
                 %>

				<tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom questext2" width="1%">&nbsp;Agency&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight" width="79%">
					    <% 
					        Response.Write("<input id='txtAgency' name='txtAgency' type='text' maxLength='100' value='" & Replace(Trim(dtHdr.Rows(0).Item("Agency")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & "  class='InputNoBorder  questext2' style='width:100%' TabIndex='7'>")
					    %>
					</td>

						<%
						    Response.Write("<td nowrap class='BorderRight BorderBottom questext2' width='1%'>")
						    Response.Write("<span id='spnReauditDateCaption' name='spnReauditDateCaption' style='" & IIf(Trim(strpRowID) <> "" And Not IsDBNull(dtHdr.Rows(0).Item("ReauditDate")) And Val(dtHdr.Rows(0).Item("Status")) = 1, "display:;", "display:none;") & "'>")
						    Response.Write("&nbsp;Reaudit Date</span></td>")
						    
						    Response.Write("<td nowrap class=' BorderBottom BorderRight' width='19%'>")
						    Response.Write("<span id='spnReauditDateValue' name='spnReauditDateValue' style='" & IIf(Trim(strpRowID) <> "" And Not IsDBNull(dtHdr.Rows(0).Item("ReauditDate")) And Val(dtHdr.Rows(0).Item("Status")) = 1, "display:;", "display:none;") & "'>")
						    Response.Write("<table width='100%' cellspacing='0' cellpadding='0' border='0'><tr>")
						    Response.Write("<td nowrap width='1%'>")
						    Response.Write(FrontObject.GetC1DateTextHTML("txtReauditDate", "hdReauditDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReauditDate")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver,, "100px","Bold"))
						    Response.Write("</td>")
						    If btnApprove.Visible Then
						        Response.Write("<td nowrap width='1%'>")
						        Response.Write("&nbsp;<input id='btnClientApproveNow' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Approve' name='btnClientApproveNow' onclick='ApproveClick()' TabIndex='22' />")
						        Response.Write("</td>")
						    End If
						    Response.Write("<td nowrap width='98%'>&nbsp;</td>")
						    Response.Write("</table></span></td>")
					    %>
					
				</tr>
			    <!--End Header------------------------------------------->
			    <%
			        Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>")
			        Response.Write("<tr bgcolor='lightyellow'><td align='center' colspan='6' valign='top'>&nbsp;")
			        Response.Write("<a id='bottom' href='javascript:CallOtherAuditReport()' class='questext'>Other Audits</a>")
			        If dtHdr.Rows(0).Item("pRowID") <> "" Then
			            Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
			            Response.Write("<a href='javascript:CallMoreDetails()' class='questext'>More Details</a>")

			            Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
			            Dim strCommText, strCommStyle As String
			            strCommText = "" : strCommStyle = ""
			            strCommText = POFxn.GetCommentText("72", strpRowID, strCommStyle, CommonFxn.User.ID, False)

			            strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & Chr(34) & "72" & Chr(34) & "," & Chr(34) & FrontObject.FixURL(cboCompliance.SelectedItem.Text, False) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
			            Response.Write("<a href='javascript:" & strValue & "' class='" & strCommStyle & "'>" & strCommText & "</a>")
			            
		    Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
			            strValue = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & Chr(34) & "72" & Chr(34) & "," & Chr(34) & FrontObject.FixURL(cboCompliance.SelectedItem.Text, False) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
			            Response.Write("<a href='javascript:" & strValue & "' class='questext" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
		    Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")

		    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
		        Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
		        Response.Write("<a href='javascript:PrintDOC(" & Chr(34) & "COMPLIANCEAUDITREPORT" & Chr(34) & ",0)' class='questext'>Print Audit Report</a>")
		        Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
		        Response.Write("<a href='javascript:PrintDOC(" & Chr(34) & "COMPLIANCEACTIONPLAN" & Chr(34) & ",0)' class='questext'>Print CAP</a>")
		        Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
		        Response.Write("<a href='javascript:PrintDOC(" & Chr(34) & "XLS_COMPLIANCEACTIONPLAN" & Chr(34) & ",2)' class='questext'>Print CAP in Excel</a>")
		    End If
			        End If
		    Response.Write("</td></tr>")
    			%>    	
                <!--Start details---------------------------------------->    
		        <tr><td colspan="4" class = "Fourpx">&nbsp;</td></tr>
			    <tr>    
					<td nowrap colspan='4' align="center">
		                <%
		                    Response.Write("<table cellspacing='0' cellpadding='3' width='400px' border='0'>")
		                    Response.Write("<tr class='silver' height='20'><td colspan='2' align='center' valign='Bottom'>")
		                    Response.Write("<span class='questext2'>Vendor:&nbsp;</span>")
		                    Response.Write("<a class='questext Bold' href='javascript:OpenDetails(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'>" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
		                    Response.Write("</td></tr>")
			                DisplayTree(Trim(dtHdr.Rows(0).Item("ComplianceID")), 0)
		                    Response.Write("<tr><td colspan='2' class='FourPx BorderTop' >&nbsp;</td></tr>")
		                    Response.Write("</table>")   
            				
			            %>
					</td>
			    </tr>
                <!--End details------------------------------------------>   
                <!--Start Remarks---------------------------------------->   
                <%
                Response.Write("<tr class='silver' height='20'><td colspan='4' align='left' valign='Bottom'>")
                    Response.Write("<span class='questext2 Bold SmallCaps'>Remarks&nbsp;</span>")
                Response.Write("</td></tr>")
                Response.Write("<tr>")
                    Response.Write("<td noWrap colspan='4' class='BorderRight BorderBottom'>&nbsp;")
				    Response.Write("<textarea id='txtRemarks' name='txtRemarks' rows='7' cols='70' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:99%' onblur='javascript:CheckTextAreaLength(this,2000)' TabIndex='24'>" & dtHdr.Rows(0).Item("Remarks") & "</textarea>")
					Response.Write("</td>")
				Response.Write("</tr>")
				%>	 
				<!--End Remarks------------------------------------------>   
				 <tr><td colspan="4" class = "Fourpx">&nbsp;</td></tr>
			    <tr>
				    <td colspan="3" class="BorderPageBottom silver XXSmall Italic" height="20">
			            <%
			                Response.Write("&nbsp;All dates are in " & iif(intDtFormat=5,"MM/dd",iif(intDtFormat=4,"dd/MM",iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy"))) & " and timimgs are in 24 hours [HH:MM] format")
			                Response.Write("<br />&nbsp;" & strAuditLog & "&nbsp;")
			            %>
				    </td>
				    <td nowrap align="Right" class="BorderPageBottom silver XXSmall" height="20">&nbsp;<a class='ancHomePage' href="#Top">Top</a></td>
			    </tr>	
		    </table>
		    <input type="hidden" name="hdRowID" id="hdRowID" value="<%=strpRowID%>" />
            <div style="display:none">
			    <input type="submit" name="btnApprove" id="btnApprove" value="Approve" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='22'/>
            </div>
            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
				Height="170px" Width="200px" 
				WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
				VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
				UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
				ClientOnAfterClose="HideC1Calendar">
		</cal1:C1Calendar>
		</form>
	</body>
</HTML>
