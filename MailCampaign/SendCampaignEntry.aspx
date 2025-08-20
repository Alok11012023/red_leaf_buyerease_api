<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SendCampaignEntry" CodeFile="SendCampaignEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSendCampaignEntry" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
	    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-left:0; margin-right:0; margin-top:0; margin-bottom:0" enableviewstate="true">
    <div runat="server">
    <script type="text/javascript" language="javascript">
		
	function StartCampaign()					
		{	
		    var jAlertAfter, jSentCount=0, jTotalMail, jStartFrom;
            
            jAlertAfter = getNumeric(document.Form1.txtAlertAfter.value);
            jStartFrom = getNumeric(document.Form1.txtStartFrom.value);
		    // -------- Set Messages ----------------------------
		    document.Form1.btnSend.disabled = true;
		    document.Form1.btnSend.value = "Sending Mails...";
		    document.all.divStartFrom.style.visibility = "hidden";
		    document.all.MailLogBody.style.visibility = "visible";
		    // --------------------------------------------------

		    // ------------- Start ------------------------------
		    DisplayMailLog("<br />&nbsp;<span class='question Bold'>Initializing Mail Object....</span>");
		    var retVal, arrRet;
			retVal = SendCampaignEntry.StartMailCampaign("<%=strSentCampaignID%>", jStartFrom);
			arrRet = retVal.value.split("|");
			if( getNumeric(arrRet[0]) == 1)
			    {
			        SendCampaignEntry.StopMailCampaign();
		            DisplayMailLog("&nbsp;<span class='ErrorMessage'>" +arrRet[1]+"</span><br />");
		            DisplayMailLog("<br />&nbsp;<span class='ErrorMessage Bold'>Campaign Aborted.</span><br />");
			        return;
			    }
            jTotalMail = getNumeric(strTrans(arrRet[1],',','')) - jStartFrom + 1;
            DisplayMailLog("&nbsp;<span class='question'>" +jTotalMail+" mails to send.</span><br /><br />");
		    // --------------------------------------------------

		    // ------------- Run --------------------------------
		    var jError=0;
		    while (jError == 0) {
                    if(jAlertAfter > 0 && (jSentCount % jAlertAfter) == 0) 
                        {
                            if(jSentCount > 0)
                                jConfMsg = jSentCount+ " out of " +jTotalMail+ " has been generated";
                            else jConfMsg = "Total " +jTotalMail+ " mail(s) to generate and send";
                            if(!confirm(jConfMsg + "\n\nClick 'OK' to continue sending\nClick 'Cancel' to abort")) 
                                {
                                    DisplayMailLog("<br />&nbsp;<span class='ErrorMessage Bold'>Campaign Aborted.</span><br />");
                                    break;
                                }
                        }

                    jError = ShowNextRecipient();
                    if(jError == 0) SendNextMail();
                    jSentCount += 1;
		        }
		    // --------------------------------------------------
		    
		    // ------------- Stop -------------------------------
		    StopCampaign();
		    // --------------------------------------------------
		    
		}

	function StopCampaign()
		{	
	        SendCampaignEntry.StopMailCampaign();
            DisplayMailLog("<br /><br />&nbsp;<a class='AncHomePage' href='javascript:OpenSendCampaignEntry()'>Click here to go back to the Campaign</a><br />");
		}

	function OpenSendCampaignEntry()
		{	
		    parent.location = "SendCampaignEntry.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strSentCampaignID%>";
		}

	function SendNextMail()					
		{	
	        var retVal = SendCampaignEntry.SendNextMail();
	        var arrRet = retVal.value.split("|");
	        
	        if(getNumeric(arrRet[0]) == 0)
                DisplayMailLog("...&nbsp;<span class='question'>mail sent.</span><br />");
            else DisplayMailLog("...&nbsp;<span class='ErrorMessage'>" +arrRet[1]+ ".</span><br />");
		}

	function ShowNextRecipient()					
		{	
		    var jString = '';
	        var retVal = SendCampaignEntry.FetchNextRecipient();
	        var arrRet = retVal.value.split("|");
			
			switch (getNumeric(arrRet[0])) {
			    case 0:             // Show Recipient Details
                        jString = "&nbsp;<span class='question'>" 
                            +arrRet[1]+ ". " 
                            +"Sending mail to " +arrRet[3]+ ( (IsBlank(arrRet[3]) || IsBlank(arrRet[4])) ? "" : " - ") +arrRet[4]
                            +" &lt;" +arrRet[5]+ "&gt;</span>";
                        DisplayMailLog(jString);
			            break;
			    case 9:             // Job Over
		                DisplayMailLog("<br />&nbsp;<span class='question Bold'>" +arrRet[1]+ " out of " +arrRet[2]+ " mails are successfully sent.</span><br />");
			            break;
			    default:             // Error
		                DisplayMailLog("&nbsp;<span class='ErrorMessage'>" +arrRet[1]+ "</span><br /><br />");
		                DisplayMailLog("&nbsp;<span class='ErrorMessage Bold'>Campaign Aborted.</span><br />");
			            break;
			    }
            return getNumeric(arrRet[0]);
		}

	function DisplayMailLog(jMsg)
		{	
		    document.all.MailLogBody.innerHTML += jMsg;
		  //     document.write(jMsg);
		}

		//-----Validations------------------------------------------
	function callSubmit(jFrom)					
		{	
			if(IsBlank(document.Form1.hdCampaignID.value) )
				{
					alert("Please select Campaign to send the mail!"); //'
					OpenHelp(771);		
					return false;
				}
			if(IsBlank(document.Form1.txtSubject.value))
				{
					alert("Please specify Subject for the Mail!"); //'
					document.Form1.txtSubject.focus();			
					return false;
				}
		    if(jFrom == 1)
		        {
			        if(IsBlank(document.Form1.hdMailingListID.value) )
				        {
					        alert("Please select Mailing List!"); //'
					        OpenHelp(772);		
					        return false;
				        }
			        if(IsBlank(document.Form1.txtFromEmailID.value) )
				        {
					        alert("Please specify Sender's Email Address!"); //'
					        document.Form1.txtFromEmailID.focus();			
					        return false;
				        }
				}
            document.Form1.hdSaveMode.value = jFrom;
			return true;
		}
		
		//----------------------------------------------------------
    	function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
            		case 'CAMPAIGNNAV':
    		               window.open("CampaignNav.aspx?OptionID=<%=strOptionID%>&CampaignMode="+jType+"&OpenMode=0");
            				break;
            		case 'CAMPAIGNENTRY':
            		        if(IsBlank(document.Form1.hdCampaignID.value))
            		                {
            		                    OpenHelp(771);
            		                    return;
            		                }
            		        if(jType==1) window.open("CampaignPreview.aspx?OptionID=<%=strOptionID%>&pRowID="+document.Form1.hdCampaignID.value+"");
            		           else window.open("CampaignEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+document.Form1.hdCampaignID.value+"");
            				break;
		           	
            		case 'MAILINGLISTENTRY':
            		        if(IsBlank(document.Form1.hdMailingListID.value))
            		                {
            		                    OpenHelp(772);
            		                    return;
            		                }
            		        window.open("MailingListEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+document.Form1.hdMailingListID.value+"");
            				break;
		           	
            		case 'CAMPAIGNSENT':
            		        window.open("SendCampaignEntry.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strSentCampaignID%>");
            				break;
		           	
				    default :
			           }
				return;
    	    }
		
		function OpenHelp(helpid)
			{
				switch (helpid) {	
					case 771:       // Campaign
							window.open("../helps/HelpForm.aspx?HelpNo="+helpid+"&IdField=hdCampaignID&TextField=hdCampaignString&TextAlso=T&SearchOn=&HelpType=&FieldIndex=-1&MoreCriteria=");
							break;

					case 772:       // Mailing List
							window.open("../helps/HelpForm.aspx?HelpNo="+helpid+"&IdField=hdMailingListID&TextField=hdMailingListName&TextAlso=T&SearchOn=&HelpType=&FieldIndex=-1&MoreCriteria=");
							break;
					default:
							break;
					}			
			}	

		 function SetCampaignHelp()
            {
                if(IsBlank(document.Form1.hdCampaignString.value)) return;
                
			    document.Form1.hdCampaignName.value = document.Form1.hdCampaignString.value;
                document.Form1.hdCampaignString.value = '';
                
                var jID = document.Form1.hdCampaignID.value;
			    var arrID = jID.split("|");
			    document.Form1.hdCampaignID.value = arrID[0];
			    document.Form1.txtSubject.value = arrID[1];
			    
			    document.all.imgCampaignPreview.disabled = false;
			    document.all.imgCampaignPreview.src = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_preview.gif" %>'
            }

		function putfilepath()
			{
			    document.Form1.txtAttachment.value = document.Form1.inpfileup.value;
                //			    var i, xFile, xst;
                //			    if(!IsBlank(document.Form1.inpfileup.value))  // && IsBlank(document.Form1.txtTitle.value))
                //			        {
                //			            xFile = document.Form1.inpfileup.value;
                //			            xst = xFile.split('\\');
                //			            xFile = xst[xst.length-1];
                //			            // xst = xFile.split('.');
                //			            // for(i=0, xFile='';i<xst.length-1;i++) xFile += ( IsBlank(xFile) ? '' : '.') + xst[i];
                //				        document.Form1.txtAttachment.value = xFile;
                //				    }
			}			
			
	    
		function back()
			{
				window.close();
			}	
		function pload()
			{
				if(<%=intRefreshNAV%> > 0) 
					{
						if(window.opener !=null && window.opener.document.Form1 !=null && window.opener.document.Form1.hdLoadUserID !=null)
								window.opener.document.Form1.hdCampaignID.value = "<%=strSentCampaignID%>";
						if(window.opener !=null && window.opener.document.Form1 !=null && window.opener.document.Form1.btnSearchGo !=null)
								window.opener.document.Form1.btnSearchGo.click();
						//window.close();
					}	

				if(<%=intRefreshNAV%> == 7)      // Send Mails
					{
					    StartCampaign();
					}	
				if(document.Form1.txtSubject != null) document.Form1.txtSubject.focus();
			}

        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="5">&nbsp;Send Mail Campaign&nbsp;</td>
					<td nowrap colspan="2" align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnBack" TabIndex='70'/>
						&nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan='5' valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
					</td>
					<td nowrap align="right" valign="top" class="BorderRight BorderBottom" colspan="2">
						<input id="btnUpdate" class="InputButtonBorder XXSmall" style="width: 60px;height: 22px" type="submit" value="Save" name="btnUpdate" runat="server" TabIndex='69' />
						<input id="btnSend" class="InputButtonBorder XXSmall" style="width: 60px;height: 22px" type="submit" value="Send" name="btnSend" runat="server" TabIndex='70' />
						&nbsp;
					</td>
				</tr>

				<!-- Campaign ------------------------------------>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">
					    <%Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CAMPAIGNNAV" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "0" & Chr(34) & ")'>Campaign</a>&nbsp;")%>
					</td>
					<td width="80%" nowrap colspan='5' class="BorderBottom">
						<%
						    Dim strValue As String
						    Response.Write("<input type='text' id='hdCampaignName' name='hdCampaignName' value='" & Replace(dtDtl.Rows(0).Item("CampaignName"), "'", "&#39;") & "' onclick='javascript:CallForm(" & Chr(34) & "CAMPAIGNENTRY" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "0" & Chr(34) & ")' readonly class='InputNoBorder AncHomePage' style='width:100%; CURSOR: pointer' TabIndex='81' />")
						    Response.Write("<input type='hidden' id='hdCampaignID' name='hdCampaignID' value='" & dtDtl.Rows(0).Item("CampaignID") & "' />")
						    Response.Write("<input type='text' id='hdCampaignString' name='hdCampaignString' value='' style='width: 0px; height: 0px' onfocus='SetCampaignHelp()' />")
						%>
					</td>
					<td width="2%" nowrap class="BorderRight BorderBottom">
						<%
						    If intMode > 0 Then
						        Response.Write("<IMG style='CURSOR: pointer' onclick='OpenHelp(771)' alt='Select Campaign' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='83' />&nbsp;")
						    End If
						    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/"
						    If Trim(dtDtl.Rows(0).Item("CampaignID")) = "" Then
						        strValue &= "blank.gif"
						    Else
						        strValue &= "icon_preview.gif"
						    End If
						    Response.Write("<IMG style='CURSOR: pointer' onclick='javascript:CallForm(" & Chr(34) & "CAMPAIGNENTRY" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")' alt='Preview Campaign' src='" & strValue & "' name='imgCampaignPreview' " & IIf(Trim(dtDtl.Rows(0).Item("CampaignID")) = "", " disabled ", "") & " TabIndex='83' />")
						%>
						&nbsp;
					</td>
				</tr>

				<!-- Mailing List -------------------------------->
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">
					    <%Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CAMPAIGNNAV" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")'>Mailing List</a>&nbsp;")%>
					</td>
					<td width="80%" nowrap colspan='5' class="BorderBottom">
						<%
						    Response.Write("<input type='text' id='hdMailingListName' name='hdMailingListName' value='" & Replace(dtDtl.Rows(0).Item("MailingListName"), "'", "&#39;") & "' onclick='javascript:CallForm(" & Chr(34) & "MAILINGLISTENTRY" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "0" & Chr(34) & ")' readonly class='InputNoBorder AncHomePage' style='width:100%; CURSOR: pointer' TabIndex='81' />")
						    Response.Write("<input type='hidden' id='hdMailingListID' name='hdMailingListID' value='" & dtDtl.Rows(0).Item("MailingListID") & "' />")
						%>
					</td>
					<td width="2%" nowrap class="BorderRight BorderBottom">
						<%
						    If intMode > 0 Then
						        Response.Write("<IMG style='CURSOR: pointer' onclick='OpenHelp(772)' alt='Select Mailing List' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='83' />&nbsp;")
						    End If
						%>
						&nbsp;
					</td>
				</tr>

				<!-- Subject ------------------------------------->
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Subject&nbsp;</td>
					<td width="98%" nowrap colspan='6' class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtSubject' name='txtSubject' type='text' maxLength='100' value='" & Replace(dtDtl.Rows(0).Item("Subject"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='12'>")%>
					</td>
				</tr>

				<!-- Sender's Email Address ---------------------->
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Sender&nbsp;</td>
					<td width="98%" nowrap colspan='6' class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtFromEmailID' name='txtFromEmailID' type='text' maxLength='100' value='" & Replace(dtDtl.Rows(0).Item("FromEmailID"), "'", "&#39;") & "' " & IIf(intMode > 0, " ", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='13'>")%>
					</td>
				</tr>
				
                <!-- Reply Email Address ------------------------->
                <tr>
                    <td class="BorderLeft BorderRight BorderBottom" nowrap="nowrap" width="2%">&nbsp;Reply To&nbsp;</td>
                    <td class="BorderRight BorderBottom" colspan='6' nowrap="nowrap" width="98%">
                        <%Response.Write("<input id='txtReplyEmailID' name='txtReplyEmailID' type='text' maxLength='100' value='" & Replace(dtDtl.Rows(0).Item("ReplyEmailID"), "'", "&#39;") & "' " & IIf(intMode > 0, " ", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='14'>")%>
                    </td>
                </tr>
                <!-- Attachment ---------------------------------->
                <tr>
                    <td class="BorderLeft BorderRight BorderBottom" nowrap="nowrap" width="2%">
                        &nbsp;Attachment&nbsp;
				    <%
				        'File Icon
				        Dim strFile, strFile1 as String
				        If Trim(dtDtl.Rows(0).Item("AttachmentFile")) <> "" Then
				            If Trim(dtDtl.Rows(0).Item("FileIcon")) <> "" Then
				                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtDtl.Rows(0).Item("FileIcon"))
				            Else
				                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
				            End If
				            strFile1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "CampaignAttachments/" & Trim(dtDtl.Rows(0).Item("AttachmentFile"))
				            Response.Write("<IMG style='CURSOR: pointer' alt='View Attachment' src='" & strFile & "' onclick='window.open(" & Chr(34) & strFile1 & Chr(34) & ")' />")
				        End If
				    %>
                    </td>
                    <td class="BorderRight BorderBottom" colspan='5' nowrap="nowrap" width="98%">
                        <%Response.Write("<input id='txtAttachment' name='txtAttachment' type='text' maxLength='100' value='" & Replace(dtDtl.Rows(0).Item("AttachmentFile"), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:100%' TabIndex='11'>")%>
                    </td>
					<td width="2%" nowrap class="BorderRight BorderBottom">
					    <input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall" onchange='putfilepath()' style="width:70px; height: 20px" />
						&nbsp;
					</td>
                </tr>
                

				<!-- Gap ----------------------------------------->
				<tr><td colspan='7' class='NinePx'>&nbsp;</td></tr>

				<!--===============================================================================================-->

				<!--====== Run Campaign ===========================================================================-->
				<%If Trim(strSentCampaignID) <> "" And intMode > 0 Then%>
				    <tr class="GroupHead" height="22">
					    <td nowrap align="left" colspan="7">&nbsp;Run Campaign&nbsp;</td>
				    </tr>
				    <tr><td width="98%" nowrap colspan='7' class="BorderLeft BorderRight FourPX">&nbsp;</td></tr>

                    <tr id='divStartFrom'>
                        <td class="BorderLeft BorderRight questions" colspan='7' align="center">
                            <%
                                Response.Write("&nbsp;Start From&nbsp;")
                                Response.Write("<input id='txtStartFrom' name='txtStartFrom' type='text' maxLength='6' value='0' class='InputBorder' style='width:50px; Text-Align: Right' onblur='checkNumeric(this,1)' TabIndex='58' />")
                                Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;")
                                Response.Write("&nbsp;Alert After&nbsp;")
                                Response.Write("<input id='txtAlertAfter' name='txtAlertAfter' type='text' maxLength='6' value='100' class='InputBorder' style='width:50px; Text-Align: Right' onblur='checkNumeric(this,1)' TabIndex='59' />")
                                Response.Write("&nbsp;")
                            %>
                        </td>
                    </tr>
                    <!-- Mail Button --------------------------------->
                    <tr>
                        <td class="BorderLeft BorderRight" colspan='7' align="center">
                            <%Response.Write("<input id='btnSend' class='InputButtonBorder XXSmall' style='width: 280px;height: 24px' type='button' value='Click here to run Mail Campaign' name='btnSend' onclick='StartCampaign()' TabIndex='60' />")%>
                        </td>
                    </tr>

                    <!-- Mail Log ------------------------------------>
                    <tr><td class="BorderLeft BorderRight BorderBottom NinePx" colspan='7'>
                        <div id='MailLogBody' style="visibility:hidden"></div>
                    </td></tr>

				    <!-- Gap ----------------------------------------->
				    <tr><td colspan='7' class='NinePx'>&nbsp;</td></tr>
				<%End If%>
				<!--===============================================================================================-->

                <!-- Mail Log ------------------------------------>
					<%
					    If Not IsDBNull(dtDtl.Rows(0).Item("SentDt")) Then
					        Response.Write("<tr>")
					        ' Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottom' width='2%'>&nbsp;Log&nbsp;</td>")
					        Response.Write("<td nowrap colspan='7' class='BorderRight BorderBottomWhite silver XXSmall Bold Italic' height='20'>")
					    
					        strValue = "&nbsp;" & Format(dtDtl.Rows(0).Item("SentMailCount"), "##,##0") & " mails sent " & _
					            " on " & Format(dtDtl.Rows(0).Item("SentDt"), "MMM d, yyyy hh:mm tt") & "" & _
					            " by " & Trim(dtDtl.Rows(0).Item("SentUserName"))
					        Response.Write(strValue)
					        Response.Write("</td>")
					        Response.Write("</tr>")
					    End If
					%>
				<!-- Audit Log ------------------------------>
				<tr>
					<td colspan='7' class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<!--td colspan='3'  class="BorderPageBottom silver XXSmall Italic" align="right">
						<%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
					</td-->
				</tr>
			</table>	
			<%
			    Response.Write("<input type='hidden' name='hdSentCampaignID' id='hdSentCampaignID' value='" & strSentCampaignID & "' />")
			    Response.Write("<input type='hidden' name='hdSaveMode' id='hdSaveMode' value='' />")

			%>
		</form>
	</body>
</HTML>
