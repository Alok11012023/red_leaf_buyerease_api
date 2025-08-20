<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Comment" CodeFile="Comment.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrComment" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
    <div runat="server">
    <script type="text/javascript" language="javascript">  
	_gsC1Win = '<%=c1WinControl.ClientID%>';
	
    function SaveComment()
        {
        var objFrame =  document.getElementById('frameEditor');
        var objPostData = objFrame.contentWindow.document.getElementById('postData');
      
             if(objFrame != null && objPostData != null) { 
                    var oEditorValue = objPostData.innerHTML;

                    document.Form1.txtNewComment.value = objPostData.innerText;
                    document.Form1.txtCommentHTML.value = strTrans(strTrans(oEditorValue,"<","&lt;"),">","&gt;");

            }

            if(IsBlank(document.Form1.txtNewSubject.value) && IsBlank(document.Form1.txtNewComment.value)) {
		            alert('Please specify your comments.');
		            document.Form1.txtNewSubject.focus();
		            return false;
		        }

            var i, str='';
            if(document.Form1.chkAttention != null) {
                    if(document.Form1.chkAttention.length == null) {
                            if(document.Form1.chkAttention.checked)
                                str += ( IsBlank(str) ? '' : '|') + document.Form1.chkAttention.value;
                        }
                        else {
                            for(i=0;i<document.Form1.chkAttention.length;i++)
                                if(document.Form1.chkAttention[i].checked)
                                    str += ( IsBlank(str) ? '' : '|') + document.Form1.chkAttention[i].value;
                        }
                }
            document.Form1.hdAttnString.value = str;
            return true;
        }    
		//-------------------------------------------------------------------------------------------------------

	function PutFileName()
		{
		    var i, xFile, xst;
		    if(!IsBlank(document.Form1.inpfileup.value))
		        {
		            xFile = document.Form1.inpfileup.value;
		            xst = xFile.split('\\');
		            xFile = xst[xst.length-1];
		            xst = xFile.split('.');
		            for(i=0, xFile='';i<xst.length-1;i++) xFile += ( IsBlank(xFile) ? '' : '.') + xst[i];
			        document.Form1.txtNewAttachment.value = xFile;
			    }
		}			

        function setNewCommentVisibility()
            {
                var jStarred = ( getInteger(document.Form1.hdNewCommentStarred.value) > 0 ? 0 : 1);
                document.Form1.hdNewCommentStarred.value = jStarred;
                document.all.imgNewCommentStarred.src = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) %>/sysimages/'
                    + ( jStarred > 0 ? 'starred.gif' : 'starred_grey.gif');
            }

		//-------------------------------------------------------------------------------------------------------
        function setOldCommentVisibility(jCommentRowID)
            {
                var jStarred, jRtnVal;
                jStarred = ( getInteger(document.Form1.hdOldCommentStarred.value) > 0 ? 0 : 1);
                jRtnVal = Comment.ComputeVisibility(jCommentRowID, jStarred).value;
                if(jRtnVal == null | jRtnVal < 0) return;
                
                document.Form1.hdOldCommentStarred.value = jStarred;
                document.all.imgOldCommentStarred.src = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) %>/sysimages/'
                    + ( jStarred > 0 ? 'starred.gif' : 'starred_grey.gif');
            }

    function ShowViewers(jCommentRowID){
    var sUrl, sTitle;
    sUrl = 'CommentViewer.aspx?OptionID=<%=strOptionID%>&pRowID='+jCommentRowID+'&CommunityID=<%=strCommunityID%>&intmode=0&ContextID=<%=strContextID%>&ContextString=<%=FrontObject.FixURL(Trim(strContextString),False)%>&ContextType=<%=strContextType%>';
    sTitle = 'Comment(s)<%=Iif(Trim(strContextString)="",""," for " & Replace(Trim(strContextString),"'","&#39;"))%>';
        jsC1Window_Show(sUrl, sTitle, 1, false, true, 300, 250) ;
    //        window.showModalDialog('CommentViewer.aspx?OptionID=<%=strOptionID%>&pRowID='+jCommentRowID+'&CommunityID=<%=strCommunityID%>&intmode=0&ContextID=<%=strContextID%>&ContextString=<%=strContextString%>&ContextType=<%=strContextType%>','_winCommL','dialogWidth:20;dialogHeight:18; edge: Sunken; center: Yes; resizable: Yes; status: Yes;');
	}

    function MailComment(jCommentRowID, jMailRowID)
	    {
	        if(IsBlank(jMailRowID)) {
	            jMailRowID = Comment.GetCommentMailRowID(jCommentRowID).value;
                if (jMailRowID == null || IsBlank(jMailRowID)) return;
	        }
	        
	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Email/SendEmail.aspx?OptionID=<%=strOptionID%>&pRowID="+jMailRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
	    }

		//-------------------------------------------------------------------------------------------------------
	function Close()
		{
			window.close(); 
		}
	function pload()
		{
				
			//--Open Email Window----------------------------------------------------------------	
            if (!IsBlank('<%=Trim(strMailRowID)%>'))
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Email/SendEmail.aspx?OptionId=<%=stroptionID%>&pRowID=<%=strMailRowID%>&Mode=1&Param=");
			//-----------------------------------------------------------------------------------			    
			
			if (<%=intCloseMe%>==1)
				{
					if(window.opener != null)
						{
							if(parent.window.opener.document.all.hdPageNo != null && parent.window.opener.document.all.btnSearch != null)
								{
									parent.window.opener.document.all.btnSearch.click();
								}
							else
								{
									if(parent.window.opener.document.all.btnPageGo != null)
										{
											parent.window.opener.document.all.btnPageGo.click();
										}
									else
										{
											if(parent.window.opener.document.all.btnSearchGo != null)
												{
													parent.window.opener.document.all.btnSearchGo.click();
												}
											else
												{
													parent.window.opener.document.submit();
												}
										}
								}
						}
					window.close();
				}	
            
            var objFrame =  document.getElementById('frameEditor');
            var objSetData = objFrame.contentWindow.document.getElementById('FCKeditor1');
            var oPost = objFrame.contentWindow.document.getElementById('postData');


            if(objFrame != null && oPost!=null) {
            
                objSetData.value = document.Form1.txtNewComment.value;//.replace(/\n/g, "<br>")
               
                if(oPost.innerHTML==''){
    	               oPost.innerHTML = strTrans(strTrans(document.Form1.txtCommentHTML.value,"&lt;","<"),"&gt;",">");
                   }
                }
		}
        </script>
    </div>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
	        <%
	            DisplayComment()
	            
	            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
	            
	            DisplayCommentReply()

                ' -- Attachment --------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td width='1%' class='GroupBorderLeft BorderTop BorderRight questions'>&nbsp;Attachment&nbsp;</td>")

                Response.Write("<td width='98%' class='BorderRight BorderTop questions'>")
                Response.Write("<input type='text' id='txtNewAttachment' name='txtNewAttachment' value='' readOnly class='InputNoBorder questions' style='width: 100%' />")
                Response.Write("</td>")

                Response.Write("<td width='1%' class='GroupBorderRight BorderTop questions'>")
                %>
				    <input id="inpfileup" type="file" runat="server" name="inpfileup" onchange="PutFileName()" class="InputButtonBorder XXSmall" style="width:70px; height: 20px" />
                <%
                Response.Write("</td>")
                Response.Write("</tr>")
                ' ----------------------------------------------------------------------

                ' -- Save Comment ------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td colspan='3' align='center' class='GroupBorderLeft GroupBorderTop GroupBorderRight questions'>")
                %>
				    <input type="submit" id="btnUpdateMail" name="btnUpdateMail" value="Save Comments & Send via Mail" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 200px; HEIGHT: 20px" />
				    <input type="submit" id="btnUpdate" name="btnUpdate" value="Save Comments" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 200px; HEIGHT: 20px" />
                <%
                Response.Write("</td>")
                Response.Write("</tr>")
                ' ----------------------------------------------------------------------
                Response.Write("<tr><td colspan='3' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")
                Response.Write("</table>")
				%>

				<%If lblErrorMsg.Visible And Trim(lblErrorMsg.Text) <> "" Then %>
					<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
				<%End If%>

                <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
                <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="False" OnEscPressedClose="True">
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

		</form>	
	</body>
</html>
