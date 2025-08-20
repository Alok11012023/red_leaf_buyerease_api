<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.CampaignEntry" CodeFile="CampaignEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCampaignEntry" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-left:0; margin-right:0; margin-top:0; margin-bottom:0">
    <div runat="server">
<script type="text/javascript" language="javascript">
		
		//-----Validations------------------------------------------
	function callSubmit()					
		{	

			if(IsBlank(document.Form1.txtCampaignTitle.value) )
				{
					alert("Please specify Campaign Name!"); //'
					document.Form1.txtCampaignTitle.focus();			
					return false;
				}            
                
            var objFrame =  document.getElementById('frameEditor');
            var objPostData = objFrame.contentWindow.document.getElementById('postData');
      
            if(objFrame != null && objPostData != null) { 
                    document.Form1.txtCampaignBodyText.value = objPostData.innerText;
                    document.Form1.txtCampaignBody.value = objPostData.innerHTML;
            }

			if(IsBlank(objPostData.innerText))
				{
					alert("Please specify a Contents!"); //'
					document.Form1.txtCampaignBody.focus();			
					return false;
				}

        

//			if(document.frames != null)
//		        {
//			        if(document.frames.frameEditor != null)
//			        {
//                        var oEditor = document.frames.frameEditor.document.getElementById('postData');
//                        document.Form1.txtCampaignBodyText.value = oEditor.innerText;
//			            document.Form1.txtCampaignBody.value = oEditor.innerHTML;
//			        }
//			    }    
		    document.Form1.txtCampaignBody.style.visibility = "hidden";
            document.Form1.txtCampaignBody.value = strTrans(strTrans(strTrans(document.Form1.txtCampaignBody.value,"<","&lt;"),">","&gt;"),"&","&amp;");
			return true;
		}
		
		//----------------------------------------------------------
		function OpenCampaign()
			{
                window.open("CampaignPreview.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strCampaignID%>");
			}
		    
		function CampaignSubject()
			{
				if(IsBlank(document.Form1.txtSubject.value))
					document.Form1.txtSubject.value=document.Form1.txtCampaignTitle.value;
			}
		    
		function back()
			{
				window.close();
			}	
		function pload()
			{
				if(<%=intRefreshNAV%>==1) 
					{
						if(window.opener !=null && window.opener.document.Form1 !=null && window.opener.document.Form1.hdLoadUserID !=null)
								window.opener.document.Form1.hdCampaignID.value = "<%=strCampaignID%>";
						if(window.opener !=null && window.opener.document.Form1 !=null && window.opener.document.Form1.btnSearchGo !=null)
								window.opener.document.Form1.btnSearchGo.click();
						//window.close();
					}	

				if(document.Form1.txtCampaignTitle != null) document.Form1.txtCampaignTitle.focus();
				if(document.all.frameEditor != null) 
				    {
				        document.all.frameEditor.height = screen.availHeight - 320;
			            //if(document.frames.frameEditor.document.all.Composition != null) document.frames.frameEditor.document.all.Composition.height = screen.availHeight - 380;
			        }

			    if (document.frames.frameEditor!= null && <%=intMode%> > 0)
				     {
                        document.frames.frameEditor.document.getElementById('FCKeditor1').value = document.Form1.txtCampaignBody.value; //.replace(/\n/g, "<br>")
                        var oPost =  document.frames.frameEditor.document.getElementById('postData');
                        if(oPost.innerHTML==''){
                                oPost.innerHTML = document.Form1.txtCampaignBody.value; //.replace(/\n/g, "<br>")
                        }
				        //document.frames.frameEditor.Composition.document.body.innerHTML = document.Form1.txtCampaignBody.value; // .replace(/\n/g, "<br>")
				     }   
			}

        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="6">&nbsp;Mail Campaign&nbsp;</td>
					<td nowrap align="right">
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
						&nbsp;
					</td>
				</tr>

				<!-- Campaign Title ------------------------------>
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Name<sup>*</sup>&nbsp;</td>
					<td width="98%" nowrap colspan='6' class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtCampaignTitle' name='txtCampaignTitle' type='text' maxLength='50' value='" & Replace(dtDtl.Rows(0).Item("CampaignTitle"), "'", "&#39;") & "' " & IIf(intMode > 0, " onblur='javascript:CampaignSubject()' ", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='11'>")%>
					</td>
				</tr>

				<!-- Subject ------------------------------------->
				<tr>
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="2%">&nbsp;Subject&nbsp;</td>
					<td width="98%" nowrap colspan='6' class="BorderRight BorderBottom">
						<%Response.Write("<input id='txtSubject' name='txtSubject' type='text' maxLength='100' value='" & Replace(dtDtl.Rows(0).Item("Subject"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' TabIndex='12'>")%>
					</td>
				</tr>

				<!-- Gap ----------------------------------------->
				<tr><td width="98%" nowrap colspan='7' class="BorderLeft BorderRight BorderBottom FourPX">&nbsp;</td></tr>

				<!-- Contents ----------------------------->
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="6">
					    &nbsp;Mail Contents&nbsp;
						<asp:dropdownlist id="cboCampaignType" runat="server" Height="22" Width="60px" Font-Size="XX-Small" TabIndex="21"></asp:dropdownlist>
					</td>
					<td nowrap align="right">
					    <%If Trim(strCampaignID) <> "" Then%>
						    <input id="btnPreview" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:OpenCampaign()" type="button" value="Preview" name="btnPreview" TabIndex='69'/>
					    <%End If %>
						&nbsp;
					</td>
				</tr>
				
				<!-- Contents ------------------------------->
				<tr>
				    <td nowrap colspan='7' class="BorderLeft BorderRight BorderBottom">
						<%
						' If cboCampaignType.SelectedValue = 0
						'     Response.Write("<textarea id='txtCampaignBody' name='txtCampaignBody' TabIndex='25' rows='25' class='inputNoBorder questions' style='width:100%' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtDtl.Rows(0).Item("CampaignBody"), "'", "&#039;") & "</textarea>")
						' Else
						    Dim strValue as String
						    If intMode > 0 Then
						        strValue = "../HTMLEditor/Editor.html"
						    Else
						        strValue = "CampaignPreview.aspx?OptionID=" & strOptionID & "&pRowID=" & strCampaignID & ""
						    End If
                            Response.Write("<iframe id='frameEditor' src='" & strValue & "'  scrolling='yes' height='300' width='100%' frameborder='1' ></iframe>")
    		    	        Response.Write("<textarea id='txtCampaignBodyText' name='txtCampaignBodyText' style='visibility:hidden' ></textarea>")
    		    	        Response.Write("<textarea id='txtCampaignBody' name='txtCampaignBody' style='visibility:hidden' >" & dtDtl.Rows(0).Item("CampaignBody") & "</textarea>")
						' End If
						%>
					</td>
				</tr>
				<!--===============================================================================================-->
				<tr><td nowrap class="BorderLeft BorderRight FourPX" colspan="7">&nbsp;</td></tr>

				<!-- Audit Log ------------------------------>
				<tr><td colspan='7' class='NinePx'>&nbsp;</td></tr>
				<tr>
					<td colspan='4' class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<td colspan='3'  class="BorderPageBottom silver XXSmall Italic" align="right">
						<%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
					</td>
				</tr>
			</table>	
			<%
			    Response.Write("<input type='hidden' name='hdCampaignID' id='hdCampaignID' value='" & strCampaignID & "' />")
			%>
		</form>
	</body>
</HTML>
