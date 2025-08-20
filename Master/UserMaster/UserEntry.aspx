<%@ Page Language="VB" MasterPageFile ="~/Project.master" AutoEventWireup="false" CodeFile="UserEntry.aspx.vb" Inherits="BuyerEaseBH.UserEntry"  EnableEventValidation="false"   %>
<%@ Register src="../../UserControl/DatePickerControlV1.ascx" tagname="DatePickerControlV1" tagprefix="uc1" %>
<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
    <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />

   		<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="6">&nbsp;<a name="Top">User Profile</a></td>
					<td nowrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnBack" TabIndex='70'/>
						&nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan='5' valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
					</td>
					<td nowrap align="right" valign="top" class="BorderRight BorderBottom" colspan="2">
						<input id="btnUpdate" class="InputButtonBorder XXSmall" style="width: 60px;height: 22px" type="submit" value="Save" name="btnUpdate" runat="server" TabIndex='69' />
						<input id="BtnCopy" class="InputButtonBorder XXSmall" style="width: 60px;height: 22px" type="submit" value="Save As" name="BtnCopy" runat="server" TabIndex='69' />
						&nbsp;
					</td>
				</tr>

				<!-- Name & Password ----------------------------->
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom questext" width="2%">&nbsp;Name<sup>*</sup>&nbsp;</td>
					<td width="28%" nowrap colspan='2' class="BorderRight BorderBottom">
						<%Response.write("<input id='txtUserName' name='txtUserName' type='text' maxLength='50' value='" & Replace( dtAddrDtl.rows(0).item("UserName"), "'", "&#39;") & "' onblur='javascript:Name()' " & iif(intMode>0,""," readonly ") & " class='InputNoBorder questext Bold' style='width:100%' TabIndex='11'>")%>
					</td>
					<td width="30%" nowrap class="BorderRight BorderBottom questext">&nbsp;
						<%
						    Response.Write("<input id='chkIsAdmin' name='chkIsAdmin' type='checkbox' value=1 " & IIf(dtAddrDtl.Rows(0).Item("IsAdmin") = 1, " checked ", "") & "' " & IIf(intMode > 0 And intMode < 3 And intUserType = 0, "", " disabled ") & " TabIndex='12'>")
						    Response.Write("&nbsp;<a class='questext2 red Bold' " & IIf(intMode > 0 And intMode < 3 And intUserType = 0, " href='javascript:SetCheckBoxByID(" & Chr(34) & "chkIsAdmin" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)' ", "") & ">Is Admin?</a>&nbsp;")
						%>
					</td>
					<td width="30%" nowrap class="BorderRight BorderBottom questext">&nbsp;
					    <%
					        Dim blnCanChange As Boolean, strValue As String
					        blnCanChange = intMode > 0 And intMode < 3
					        If blnCanChange And dtAddrDtl.Rows(0).Item("recEnable") = 0 Then
					            blnCanChange = (intTotalLicensesBought = 0 Or intTotalLicensesUsed < intTotalLicensesBought)
					        End If

					        Response.Write("<input id='chkRecEnable' name='chkRecEnable' type='checkbox' value=1 " & IIf(dtAddrDtl.Rows(0).Item("recEnable") = 1, " checked ", "") & "' " & IIf(blnCanChange, "", " disabled ") & " TabIndex='12' />")
					        Response.Write("&nbsp;<a class='questext' " & IIf(blnCanChange, " href='javascript:SetCheckBoxByID(" & Chr(34) & "chkRecEnable" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)' ", "") & ">Is Active?</a>&nbsp;")
						 
						%>
					</td>
					
			   <td nowrap class=" BorderRight BorderBottom questext">&nbsp;Photo&nbsp;</td>
				<%If intMode > 0 Then%>
				    <td nowrap class="BorderLeft BorderRight BorderBottom">
					    <input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall" style="WIDTH:100%; HEIGHT:20px" tabindex='33' />
				    </td>
				<%else %>
				    <td nowrap class=" BorderRight BorderBottom questext">&nbsp;</td>
				<%end if %>		   
				</tr>

				<!-- Login Name, Local Only ------>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom questext">&nbsp;Login As&nbsp;</td>
					<td nowrap colspan='3' class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtLoginName' name='txtLoginName' type='text' maxLength='50' value='" & Replace(dtAddrDtl.Rows(0).Item("LoginName"), "'", "&#39;") & "' onblur='javascript:Name()' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext Bold' style='width:100%' TabIndex='13' />")%>
					</td>
					<td width="30%" nowrap class="BorderRight BorderBottom questext">&nbsp;
						<%
						    Response.Write("<input id='chkLocalOnly' name='chkLocalOnly' type='checkbox' value=1 " & IIf(dtAddrDtl.Rows(0).Item("LocalOnly") = 1, " checked ", "") & "' " & IIf(intMode > 0 And intMode < 3, "", " disabled ") & " TabIndex='14' />")
						    Response.Write("&nbsp;<a class='questext2 red Bold' " & IIf(intMode > 0 And intMode < 3, " href='javascript:SetCheckBoxByID(" & Chr(34) & "chkLocalOnly" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)' ", "") & ">Local Access Only?</a>&nbsp;")
						%>
					</td>
					<td nowrap colspan='2' rowspan='<%=Iif(dtAddrDtl.rows(0).item("ContactType") > 0,6,4)%>' align="center" class="BorderRight BorderBottom">
	                    <%
						    Dim strValue1 As String
							If Trim(dtAddrDtl.rows(0).item("ImageName")) <> "" Then
								strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "UserProfile\" & Trim(dtAddrDtl.Rows(0).Item("ImageName"))
	                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
	                             "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue1, "/", "!~|") & _
	                             "&Width=80&Height=30"
								Response.write("<img border='0' alt='' name='sketch' src='" & strValue1 & "'/>")
							Else
								Response.write("&nbsp;")
							End If 
						%>
						</td>
				</tr>

				<!-- Associate ID ---------------------------->
				<%If dtAddrDtl.rows(0).item("ContactType") > 0 Then %>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom questext">
						<%="&nbsp;" & Iif(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSO" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Format(intUserType,"0#") & Chr(34) & ")'>","") & Replace( dtAddrDtl.rows(0).item("ContactTypeName"), "'", "&#39;") & "</a>"%>
					&nbsp;</td>
					<td nowrap colspan='4' class="BorderRight BorderBottom questext Bold">
						<%
						    Response.Write("<input id='hdContactName' name='hdContactName' type='text' value='" & Replace(dtAddrDtl.Rows(0).Item("ContactName"), "'", "&#39;") & "' " & IIf(CommonFxn.User.ContactType < 1, "onclick='javascript:CallForm(" & Chr(34) & "ASSO" & Chr(34) & ",  hdContactID.value, " & Chr(34) & Format(intUserType, "0#") & Chr(34) & ")'", "") & " readonly class='InputNoBorder questext Bold" & IIf(CommonFxn.User.ContactType = 0, " AncHomePage", " questext Bold") & "' style='width:90%" & IIf(CommonFxn.User.ContactType < 1, "; CURSOR: pointer", "") & "' TabIndex='81'>")
						    Response.Write("<input id='hdContactID' name='hdContactID' type='hidden' value='" & dtAddrDtl.Rows(0).Item("fContactID") & "' > ")
						    Response.Write("<input type='text' id='hdContactName2' name='hdContactName2' value='' readonly style='width:0px;height:0px' onfocus='javascript:ContactSelected()' />")
						    If intMode <> 0 And CommonFxn.User.ContactType = 0 Then
						        Response.Write("<img style='cursor: pointer' onclick='OpenHelp(" & IIf(dtAddrDtl.Rows(0).Item("ContactType") = 21, "796", IIf(dtAddrDtl.Rows(0).Item("ContactType") = 2, "232", "230")) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='83' />")
						    End If
						%>
					</td>
				</tr>

				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom questext">&nbsp;Contact&nbsp;</td>
					<td nowrap colspan='2' class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboAssoContact" runat="server" Height="22" Width="100%" cssClass='questext' TabIndex="1"></asp:dropdownlist>
						<%
					        If Not cboAssoContact.Visible And cboAssoContact.Items.Count > 0 Then
					            Response.Write("<span class='questext Bold'>&nbsp;" & cboAssoContact.SelectedItem.Text & "&nbsp;</span>")
					        End If
						%>
					</td>
					<td width="30%" nowrap class="BorderRight BorderBottom questext" colspan='2'>&nbsp;
						<%
						    Response.write("<input id='chkReportOnly' name='chkReportOnly' type='checkbox' value=1 " & Iif( dtAddrDtl.rows(0).item("ReportOnly")=1, " checked ", "") & "' " & iif(intMode>0 And intMode<3,""," disabled ") & " TabIndex='12' />")
						    Response.Write("&nbsp;<a class='questext' " & IIf(intMode > 0 And intMode < 3, " href='javascript:SetCheckBoxByID(" & Chr(34) & "chkReportOnly" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)' ", "") & ">Reports Only</a>&nbsp;")
						%>
					</td>
				</tr>
				<%End If %>
				<!-- EmpCode,Pan,Photo------------------------>
				<tr>
				<td nowrap class="BorderLeft BorderRight BorderBottom questext">&nbsp;Emp Code&nbsp;</td>
				<td nowrap  colspan='2'class=" BorderRight BorderBottom questext">
				<%Response.Write("<input id='txtEmpCode' name='txtEmpCode' type='text' maxLength='20' value='" & Replace(dtAddrDtl.Rows(0).Item("EmpCode"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:98%' TabIndex='15' />")%>
				</td>
				<td nowrap class=" BorderRight BorderBottom questext">&nbsp;PAN&nbsp;</td>
				<td nowrap  class=" BorderRight BorderBottom questext">
				<%Response.Write("<input id='txtPan' name='txtPan' type='text' maxLength='20' value='" & Replace(dtAddrDtl.Rows(0).Item("PanNo"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:98%' TabIndex='16' />")%>
				</td>
				</tr>

				<!-- Email, Title & Image ------------------------>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom questext">&nbsp;Email&nbsp;</td>
					<td nowrap colspan='2' class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtMail' name='txtMail' type='text' maxLength='100' value='" & Replace(dtAddrDtl.Rows(0).Item("Email"), "'", "&#39;") & "' onblur='checkEmail(this,1)' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:98%' TabIndex='17' />")%>
					</td>			
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Title&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtDesg' name='txtDesg' type='text' maxLength='100' value='" & Replace(dtAddrDtl.Rows(0).Item("Desg"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:98%' TabIndex='17' />")%>
					</td>
				</tr>

				<!-- WebURL  ------------------------>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom questext">&nbsp;Web&nbsp;</td>
					<td nowrap colspan='4' class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtUrl' name='txtUrl' type='text' maxLength='100' value='" & Replace(dtAddrDtl.Rows(0).Item("WebUrl"), "'", "&#39;") & "' onblur='checkWebURL(this,1)' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:98%' TabIndex='18' />")%>
					</td>
                </tr>

				<!-- Address  & Phone -->
				<tr>
					<td nowrap rowspan='7' class="BorderLeft BorderRight BorderBottom questext" valign='top'>&nbsp;Address&nbsp;</td>
					<td nowrap rowspan='5' colspan='4' class="BorderRight BorderBottom questext">
						<%Response.Write("<TEXTAREA id='txtAddress' name='txtAddress' rows='5' cols='80' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:100%' onblur='javascript:CheckTextAreaLength(this,250)' TabIndex='19'>" & dtAddrDtl.Rows(0).Item("Address") & "</TEXTAREA>")%>
					</td>
				    <td nowrap rowspan='2' class="BorderRight BorderBottom questext" valign='top'>&nbsp;Phone&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtPhone1' name='txtPhone1' type='text' maxLength='50' value='" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo1"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " checkPhone(this,1) class='InputNoBorder questext' style='width:100%' TabIndex='34'>")%>
					</td>
				</tr>
				
				<!-- Phone 2 -->
				<tr>
					<td nowrap class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtPhone2' name='txtPhone2' type='text' maxLength='50' value='" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo2"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " checkPhone(this,1) class='InputNoBorder questext' style='width:100%' TabIndex='35'>")%>
					</td>
				</tr>
				
				<!-- Fax -->
				<tr>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Fax&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtFax' name='txtFax' type='text' maxLength='50' value='" & Replace(dtAddrDtl.Rows(0).Item("Fax"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " checkPhone(this,1) class='InputNoBorder questext' style='width:100%' TabIndex='36'>")%>
					</td>
				</tr>
				
				<!-- Page Size  -->
				<tr>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Page Size&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtPageSize' name='txtPageSize' type='text' maxLength='10' value='" & dtAddrDtl.Rows(0).Item("PageSize") & "' onblur='checkInteger(this,0)' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:100%' TabIndex='37'>")%>
					</td>
				</tr>
				
                <!-- Tooltip  -->
				<tr>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Tooltip&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<asp:dropdownlist id="cboShowToolTip" runat="server" CssClass="questext" Height="22" Width="120px" Font-Size="X-Small" TabIndex="38"></asp:dropdownlist>
					</td>
				</tr>

				<!-- City, State, & Date Format -->
				<tr>
					<td nowrap class="BorderRight BorderBottom questext" width="1%">&nbsp;City&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtCity' name='txtCity' type='text' maxLength='60' value='" & Replace(dtAddrDtl.Rows(0).Item("City"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:100%' TabIndex='20'>")%>
					</td>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;State&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtState' name='txtState' type='text' maxLength='50' value='" & Replace(dtAddrDtl.Rows(0).Item("State"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:98%' TabIndex='21'>")%>
					</td>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Date Format&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<asp:dropdownlist id="cboDateFormat" runat="server" CssClass="questext" Height="22" Width="120px" Font-Size="X-Small" TabIndex="38"></asp:dropdownlist>
					</td>
	             
				</tr>

				<!-- Zip, Country, & Alert Level -->
				<tr>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Zip&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<%Response.Write("<input id='txtZip' name='txtZip' type='text' maxLength='20' value='" & Replace(dtAddrDtl.Rows(0).Item("Zip"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext' style='width:100%' TabIndex='22'>")%>
					</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<%
						    Response.Write("&nbsp;" & Iif(CommonFxn.User.ContactType = 0,"<a class='questions'  TabIndex='23' href='javascript:CallForm(" & Chr(34) & "185" & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Country</a>","Country"))
						%>
					&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<%
						    'Response.Write(FrontObject.GetHelpHTMLTextBox("hdText", "hdID", Replace(dtAddrDtl.Rows(0).Item("Country"), "'", "&#39;"), dtAddrDtl.Rows(0).Item("CountryID"), False , , , , , , , "OpenHelp(5)", BuyerEaseBH.FrontCommon.ShowMode.None ,  ,"120px" , "questext"))
						    Response.Write("<input id='hdText' name='hdText' type='text' maxLength='100' value='" & Replace(dtAddrDtl.Rows(0).Item("Country"), "'", "&#39;") & "' readonly class='InputNoBorder questext' style='width:120px' TabIndex='24' />")
						    Response.Write("<input type='hidden' value='" & dtAddrDtl.Rows(0).Item("CountryID") & "' name='hdID' id='hdID'  > ")
						    If intMode <> 0 Then
						        Response.Write("<IMG style='CURSOR: pointer' onclick='OpenHelp(5)' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='83'>")
						    End If
						%>
					</td>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Alert Level&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboAlertLevel" runat="server" CssClass="questext" Height="22" Width="120px" Font-Size="X-Small" TabIndex="38"></asp:dropdownlist>
					</td>    	        
				</tr>

				<!-- Date of Birth, Anniversary, & Reporting -->
				<tr>
					<td colspan='2' nowrap class="BorderLeft BorderRight BorderBottom questext">&nbsp;Date of Birth&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
					    <%
					         Response.Write(FrontObject.GetC1DateTextHTML("txtBirthDt", "hdBirthDt", CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("BirthDt")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
					    %>
					</td>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Anniversary&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext" >
				        <%
				            Response.Write(FrontObject.GetC1DateTextHTML("txtAnniversaryDt", "hdAnniversaryDt", CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("AnniversaryDt")), , intMode > 0, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
					    %>
					</td>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Reporting&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">					    
						<asp:dropdownlist id="cboReportSelection" runat="server" CssClass="questext" Height="22" Width="120px" Font-Size="X-Small" TabIndex="38"></asp:dropdownlist>
			    	</td>
				</tr>
				
				<!-- Date of Joining,Leaving, & Lease Till -->
				<tr>
				    <td nowrap colspan='2' class="BorderRight BorderBottom questext">&nbsp;Joining&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
					    <%
					        Response.Write(FrontObject.GetC1DateTextHTML("txtJoiningDt", "hdJoiningDt", CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("JoiningDt")), , intMode > 0 And intMode < 3, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
					    %>
					</td>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Leaving&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">				    
					    <%
					        Response.Write(FrontObject.GetC1DateTextHTML("txtLeavingDt", "hdLeavingDt", CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("LeavingDt")), , intMode > 0 And intMode < 3, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
					    %>
					</td>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Lease Till&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext2">
                     
					    <%
					        blnCanChange = intMode > 0 And intMode < 3
					        If blnCanChange And dtAddrDtl.Rows(0).Item("IsLeaseExpired") > 0 Then
					            blnCanChange = (intTotalLicensesBought = 0 Or intTotalLicensesUsed < intTotalLicensesBought)
					        End If

					        strValue = FrontObject.GetC1DateTextHTML("txtLeaseTill", "hdLeaseTill", CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("LeaseTill")), , blnCanChange, , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , IIf(dtAddrDtl.Rows(0).Item("IsLeaseExpired") > 0, "red", ""))
					        If Not blnCanChange And IsDBNull(dtAddrDtl.Rows(0).Item("LeaseTill")) Then
					            strValue = "Unlimited<span style='display:none'>" & strValue & "</span>"
					        End If
					        Response.Write(strValue)
					   %>
					</td>
				</tr>

				<!-- Base Language, Second Language, & Dashboard -->
				<tr>
					<td nowrap colspan='2' class="BorderRight BorderBottom questext">&nbsp;Base Language&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
					   <asp:dropdownlist id="cboBaseLanguage" runat="server" CssClass="questext" Height="22" Width="120px" Font-Size="X-Small" TabIndex="38"></asp:dropdownlist>
					</td>
				    <td nowrap class="BorderRight BorderBottom questext">&nbsp;Second Language&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">				    
					   <asp:dropdownlist id="cboSecondLanguage" runat="server" CssClass="questext" Height="22" Width="120px" Font-Size="X-Small" TabIndex="39"></asp:dropdownlist>
					</td>
					<td nowrap class="BorderRight BorderBottom questext">&nbsp;Dashboard&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">
						<asp:dropdownlist id="cboDashboardOptionID" runat="server" CssClass="questext" Height="22" Width="120px" Font-Size="X-Small" TabIndex="40"></asp:dropdownlist>
			    	</td>			
				</tr>
				<!--===============================================================================================-->
                
                <!-- OffLine Inspection Enable & Static IP and MAC ID (By DK 02MAR 15)-->
               
                <%
                    Response.Write(" <tr " & IIf(blnOffLineInspectionEnable, "", "style='display:none;'") & " > ")
                    
                    %>
               
                <td nowrap colspan='2' class='BorderRight BorderBottom questext'>&nbsp;Inspection Enable&nbsp;</td>
                <td nowrap class='BorderRight BorderBottom questext'>
                <asp:dropdownlist id="cboOffLineInspection" runat="server" CssClass="questext" Height="22" Width="120px" Font-Size="X-Small" TabIndex="38">
                <asp:ListItem Enabled="true" Value='0'>On Line</asp:ListItem>
                <asp:ListItem Value='1'>Off Line</asp:ListItem>
                <asp:ListItem Value='2'>Both</asp:ListItem>
                </asp:dropdownlist>
                </td>
                <td nowrap class="BorderRight BorderBottom questext">&nbsp;Static IP&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">				    
					   <%Response.Write("<input id='txtOffLineInspectionStaticIP' name='txtOffLineInspectionStaticIP' type='text' maxLength='50' value='" & Replace(dtAddrDtl.Rows(0).Item("OffLineInspectionStaticIP"), "'", "&#39;") & "' readonly class='InputNoBorder questext Bold' style='width:100%'  />")%>
					</td>

               <td nowrap class="BorderRight BorderBottom questext">&nbsp;MAC ID&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom questext">				    
					   <%Response.Write("<input id='txtOffLineInspectionMACID' name='txtOffLineInspectionMACID' type='text' maxLength='50' value='" & Replace(dtAddrDtl.Rows(0).Item("OffLineInspectionMACID"), "'", "&#39;") & "' readonly class='InputNoBorder questext Bold' style='width:100%'  />")%>
					</td>

                </tr>
                <!--===============================================================================================-->
				<tr><td nowrap class="BorderLeft BorderRight FourPX" colspan="7"></td></tr>
				
				<tr><td colspan='7' class='FourPX'>&nbsp;</td></tr>
                <tr bgcolor='lightyellow'><td align='center' colspan='7' valign='top'>&nbsp;
                
                <%
                    If Trim(strUserID) <> "" And intMode > 0 then 
                        If dtAddrDtl.rows(0).item("ContactType") = 0 Then
					        Response.Write("<a href='javascript:OpenTask()' class='questext Bold'>Task To-do</a>")
					        Response.Write("<span class='questext'>&nbsp;|&nbsp;</span>")
				        End If
    		
		                Response.Write("<a href='javascript:SetPassword()' class='" & Iif(CommonFxn.User.UserPreferences.Item("PasswordExpired") = 1,"ErrorMessgae","questext") & " Bold'>Set Password</a>")
                        Response.Write("<span class='questext'>&nbsp;|&nbsp;</span>")
                        Response.Write("<a href='javascript:SetShortcuts()' class='questext Bold'>Shortcut Menu</a>")

                        If intMode = 2 Then
                            Response.Write("<span class='questext'>&nbsp;|&nbsp;</span>")
                            Response.Write("<a href='javascript:UserRights()' class='questext Bold'>User Rights</a>")
                            Response.Write("<span class='questext'>&nbsp;|&nbsp;</span>")
                            Response.Write("<a href='javascript:PushUserRights()' class='questext Bold'>Copy Rights</a>")
                            Response.Write("<span class='questext'>&nbsp;|&nbsp;</span>")
                            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                                Response.Write("<a href='javascript:PrintProfile()' class='questext Bold'>Print Profile</a>")
                            End If
                        End If
                    End If
                %>
                
			   </td></tr>
			   <tr><td colspan='7' class='FourPX'>&nbsp;</td></tr>
			</table>
			<%
                Response.Write("<input type='hidden' name='hidsub' id='hidsub' value='" & strUserID & "," & intUserType & "," & strContactID & "," & intMode & "' />")
			%>
            
</asp:Content>
