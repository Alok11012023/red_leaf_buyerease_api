<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ComplianceRight" CodeFile="ComplianceRight.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrComRights" runat="server">
 <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat ="server" id="cssLink" rel="stylesheet" type="text/css" />   
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
			<table width="100%" cellspacing="0" cellpadding="1" border="0">
				<tr class='silver'>
					<td width='90%' noWrap align="left" colspan="4" height="22">&nbsp;<%=strHeading%></td>
					<td width='10%' colspan="2" valign="middle" noWrap align="right">&nbsp;
							<%if False And intOpenMode <> 1 then%>
								<input id="btnbck" class="InputTopButton" style="width: 46px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnbck" />
							<%End if%>
						&nbsp;
					</td>
				</tr>
				<tr><td colspan="6" class="FourPX BorderRight">&nbsp;</td></tr>
				<tr>
				    <td width='70%' align="left" colspan="3" valign="top" class="BorderLeft">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				
				    <td nowrap width='30%' colspan="3" align="right" valign="top" class="BorderRight">&nbsp;
			            <input id='btnUpdate' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' runat="server" type='submit' value='Update' name='btnUpdate' TabIndex='20' />
				        <%
				            If intMode > 0 And dtHdr.Rows(0).Item("pRowID") <> "" And intLevel < 2 And dtQues.Rows.Count < 1 And Trim(dtHdr.Rows(0).Item("Caption1")) = "" And Trim(dtHdr.Rows(0).Item("Caption2")) = "" Then
	                            Response.Write("<input id='btnSection' class='InputButtonBorder XXSmall' style='width: 110px; height: 20px' type='button' value='Add " & Iif(intLevel = 1,"Sub-","") & "Section' onclick='AddSection()' name='btnSection' TabIndex='20' />&nbsp;")
				            End If 
				        %>        
		                <input id='btnDelete' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' runat="server" type="submit" value='Delete' name='btnDelete' TabIndex='21' />&nbsp;
				        <%
				            If Trim(strComplianceID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
				                Response.Write("<input type='button' id='btnPrint' name='btnPrint' value='Print' onclick='PrintTemplate()' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px'/>&nbsp;")
				            End If
				        %>        
					</td>
				</tr>
				<tr><td colspan="6" class="FourPX BorderRight">&nbsp;</td></tr>

			    <!-- Name ------------------------------------>
			    <tr>    
					<td nowrap width='10%' class="BorderLeft BorderTop BorderRight BorderBottom">&nbsp;Name<sup>*</sup>&nbsp;</td>
					<td colspan="2" nowrap class="BorderTop BorderRight BorderBottom">
						<%Response.Write("<input id='txtName' name='txtName' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("Descr"), "'", "&#39;") & "' " & Iif(intMode > 0, "", " readonly ") & " class='InputNoBorder Bold' style='width:100%' TabIndex='1'>")%>
					</td>
			        <%
			            If intLevel > 0 Then
			                Response.Write("<td width='1%' nowrap align='left' valign='top' class='BorderTop BorderRight BorderBottom'>&nbsp;Rating&nbsp;</td>")
			                Response.Write("<td width='10%' colspan='2' nowrap align='left' valign='top' class='BorderTop BorderRight BorderBottom'>")
			                Response.Write("<input type='checkbox' id='ChkRating' name='ChkRating' " & IIf(intMode <> 0, "", "disabled") & " " & IIf(dtHdr.Rows(0).Item("Rating") = 0, "", "Checked") & " value='" & dtHdr.Rows(0).Item("Rating") & "' onclick='CheckRatingClick()'/>")
    						    Response.Write("<input id='txtMaxRating' name='txtMaxRating' type='text' maxLength='4' value='" & Format(dtHdr.Rows(0).Item("MaxRating"),"0") & "' " & Iif(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='text-align:right; width:60px' onblur='checkInteger(this,0)' TabIndex='2'>")
			                Response.Write("</td>")
			            Else
			                Response.Write("<td width='1%' nowrap align='left' valign='top' class='BorderTop BorderRight BorderBottom'>&nbsp;Type&nbsp;</td>")
			                Response.Write("<td width='1%' colspan='2' nowrap align='left' valign='top' class='BorderTop BorderRight BorderBottom'>")
			                Response.Write("<table nowrap style='width:1%'>")
			                Response.Write("<tr><td>")
			                Response.Write(FrontObject.BuildHTMLRadioList("Initial~1|Regular~0", "ComplianceType", Val(dtHdr.Rows(0).Item("ComplianceType")), intMode > 0))
			                Response.Write("</td></tr>")
			                Response.Write("</table>")
			                Response.Write("&nbsp;</td>")
			        
			            End If
			        %>
			    </tr>

			    <!-- Order ----------------------------------->
				<%
				    If dtHdr.Rows(0).Item("pRowID") <> "" And intMode > 0 Then
			        Response.Write("<tr>")  
					    Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottom' style='width:10%'>&nbsp;Order&nbsp;</td>")
				        Response.Write("<td colspan='5' nowrap align='left' valign='top' class='BorderRight BorderBottom' style='width:90%'>")
				        Response.Write("<table nowrap style='width:1%'>")
				        Response.Write("<tr><td>")
				        Response.Write(FrontObject.BuildHTMLRadioList("As it is~0|Move Up~1|Move Down~2", "OptOrder", 0))
				        Response.Write("</td></tr>")
				        Response.Write("</table>")
				        Response.Write("&nbsp;</td>")
			        Response.Write("</tr>")
	                End if 
	            %>

				<tr><td colspan="6" class="FourPX BorderRight BorderLeft">&nbsp;</td></tr>


			    <%If intLevel = 0 Then%>
			        <!-- Grades HTC -------------------------------------------------->
			        <tr>
			            <td nowrap valign="top" align="center" colspan="6" class="BorderLeft BorderRight">
                        <table id="Criteria_Table" name="Criteria_Table" cellspacing="0" cellpadding="2" width="300px" border="0" borderColor="silver">
    		            </table>
		                </td>
		            </tr>
			        <!-- End - Grades HTC -------------------------------------------->
			    <%Elseif dtHdr.Rows(0).Item("MyChildren") < 1%>
			        <!-- Particulars ------------------------------------------------->
                    <tr>
                        <td valign="top" rowspan="2" width='90%' colspan="4" class="BorderLeft BorderRight">
                         <table  id="Questions_Table" name="Questions_Table"  cellspacing="0" cellpadding="2" width="100%" border="0" borderColor="silver">
                        </table>
                        </td>
                       <td nowrap valign='middle' width='10%' colspan="2" align="center" class="BorderRight">
			                <%If intMode > 0 Then%>
                                <input type='button' disabled id='btnQuestions_Shuffle_Top' name='btnQuestions_Shuffle_Top' onclick='Questions_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='WIDTH:40px'>
                                <span class='FourPX'><br /><br /></span>
                                <input type='button' disabled id='btnQuestions_Shuffle_Up' name='btnQuestions_Shuffle_Up' onclick='Questions_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='WIDTH:40px'>
                                <span class='FourPX'><br /><br /></span>
                                <input type='button' disabled id='btnQuestions_Shuffle_Dn' name='btnQuestions_Shuffle_Dn' onclick='Questions_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='WIDTH:40px' />
                                <span class='FourPX'><br /><br /></span>
                                <input type='button' disabled id='btnQuestions_Shuffle_Last' name='btnQuestions_Shuffle_Last' onclick='Questions_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='WIDTH:40px' />
                                <span class='NinePX'><br /><br /></span>
                                <input type='button' disabled id='btnQuestions_Shuffle_MoveTo' name='btnQuestions_Shuffle_MoveTo' onclick='Questions_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='WIDTH:60px' />
			                <%End if%>
    		            </td>
                    </tr>  

				    <tr><td colspan="3" width='10%' align='right' valign='bottom' class="BorderRight BorderLeft">
				        <table width="100%" cellspacing="0" cellpadding="1" border="0">
                            <tr height='18'>
                               <td nowrap colspan="3" width='10%' valign='bottom' align="center" class="silver questions Bold">Additional Columns</td>
                            </tr>  
                            <tr height='18'>
                               <td nowrap colspan="1" width='1%' valign='top' align="right" class="BorderLeft BorderRight BorderBottom">&nbsp;1.</td>
                               <td nowrap colspan="2" width='9%' valign='top' align="left" class="BorderRight BorderBottom">
                                    <%Response.Write("<input id='txtInfo1' name='txtInfo1' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("Caption1"), "'", "&#39;") & "' " & Iif(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='1'>")%>
                               </td>
                            </tr>  
                            <tr height='18'>
                               <td nowrap colspan="1" width='1%' valign='top' align="right" class="BorderLeft BorderRight BorderBottom">&nbsp;2.</td>
                               <td nowrap colspan="2" width='9%' valign='top' align="left" class="BorderRight BorderBottom">
                                    <%Response.Write("<input id='txtInfo2' name='txtInfo2' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("Caption2"), "'", "&#39;") & "' " & Iif(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='1'>")%>
                               </td>
                            </tr>  
				        </table>
				    </td></tr>

			        <!-- End - Particulars HTC --------------------------------------->
			    <%End If%>

		        <!-- Audit Log / Footer ------------------------------------------>
		        <tr><td colspan="6" class = "NinePx BorderLeft BorderRight">&nbsp;</td></tr>
			    <tr>
				    <td colspan="5" width='99%' class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
				    <td nowrap width='1%' align="Right" class="BorderPageBottom silver XXSmall" height="20">&nbsp;<a class='ancHomePage' href="#Top">Top</a>&nbsp;</td>
			    </tr>	
		    </table>
			
			<!--Hidden------------------------------------>
			<input id="hdQuesDetail" type="hidden" name="hdQuesDetail" />
			<input id="hdRatingChk" type="hidden" name="hdRatingChk" />
			<input id="hdCriteriaDetail" type="hidden" name="hdCriteriaDetail" />
			<!-------------------------------------------->
            <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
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

		</form>
	</body>
</HTML>
