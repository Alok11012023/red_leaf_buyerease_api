<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MandatoryEnclNav" CodeFile="MandatoryEnclNav.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<HTML xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMandtEnclNav" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pLoad()" leftMargin="0" topMargin="0" rightMargin="0" bottomMargin="0">
    <div runat="server">
<script language="javascript">  
		
    function EnclouserDtlAdd(intEnclAction)
	    {
		    var jEnclType='';
			if(intEnclAction=='30') EnclDtlEdit('',jEnclType);
	    } 
	 function EnclDtlEdit(strprowid, ienclype)
	    {
	        var iMode = 1;
		    window.open("EnclEntry.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strContextID%>&ContextType=<%=strContextType%>&EnclType="+ienclype+"&Mode=<%=intMode%>&pRowID="+strprowid+"&IsMandatory=1&NumVal=","Enclouser_Details","toolbars=no, scrollbars=no, status, width=450, height=150");
		   
	    }  
	function checkAll()
		{
			var I ;		
			if (document.Form1.chkRemEncl.length == undefined)
					document.Form1.chkRemEncl.checked = document.Form1.chkEncAll.checked;
			else					
				for (I=0;I<document.Form1.chkRemEncl.length;I++)
					document.Form1.chkRemEncl(I).checked = document.Form1.chkEncAll.checked;
		}	
	function onSubmit()
	    {
	        var f=document.Form1;
	        var n;
	        var strDetail;
	        strDetail='';
	        
	         if(<%=dtEnclosure.rows.count%>==1)
	            {
	            
	                 strDetail = f.hdpRowID.value + 
		                        '|' + f.txtApproveDate.value +
		                        '|' + f.txtApprovedBy.value;
		                        
		                        if (f.chkApprove.checked) 
		                            strDetail=strDetail + '|' + '<%=strUserID%>' ;
		                        else
		                            strDetail=strDetail + '|' ;    
		                             
		                        strDetail=strDetail +     
		                        '|' + ((f.chkApprove.checked) ? 1 : 0) +
		                        '|' + ((f.chkRemEncl.checked) ? 1 : 0); 
	            }
	       else if(<%=dtEnclosure.rows.count%>>1)
	            {
    	        
	                 for(n=0; n<=<%=dtEnclosure.rows.count -1%>;n++)
	                    {
	                        strDetail = strDetail  + ((strDetail=='') ? "" : "~") +
		                            f.hdpRowID[n].value + 
		                            '|' + f.txtApproveDate[n].value +
		                            '|' + f.txtApprovedBy[n].value +
		                            '|' + f.hdUserID[n].value +
		                            '|' + ((f.chkApprove[n].checked) ? 1 : 0) +
		                            '|' + ((f.chkRemEncl[n].checked) ? 1 : 0); 
	                    }
	             }       
	        document.Form1.hdEnclValues.value = strDetail;
	        return true; 	
	    }    
	function ApproveClick()
	    {
	        var j;
	       if(<%=dtEnclosure.rows.count%>==1)
	        {
	            if (document.Form1.chkApprove.checked) 
	                    {
	                        document.Form1.txtApproveDate.value = '<%=format(Now,"dd/MM/yyyy")%>';//+' '+'<%=format(Now,"hh:mm")%>';
	                        document.Form1.txtApprovedBy.value = '<%=strUserName%>';
	                        document.Form1.hdUserID.value = '<%=strUserID%>';
	                        	                        
	                    }
	                else
				        {
				             document.Form1.txtApproveDate.value = "";
				             document.Form1.txtApprovedBy.value = "";
				             document.Form1.hdUserID.value = "";
				            
				        }      
	        }
	       else if(<%=dtEnclosure.rows.count%>>1)
	        {
	        for(j=0; j<=<%=dtEnclosure.rows.count -1%>;j++)
	            {
	                if (document.Form1.chkApprove[j].checked) 
	                    {
	                       
	                        document.Form1.txtApproveDate[j].value = '<%=format(Now,"dd/MM/yyyy")%>';//+' '+'<%=format(Now,"hh:mm")%>';
	                        document.Form1.txtApprovedBy[j].value = '<%=strUserName%>';
	                        document.Form1.hdUserID[j].value = '<%=strUserID%>';
	                         //alert(document.Form1.hdUserID[j].value);
	                        
	                    }
	                else
				        {
				             document.Form1.txtApproveDate[j].value = "";
				             document.Form1.txtApprovedBy[j].value = "";
				             document.Form1.hdUserID[j].value = "";
				            
				        }        
	            }
	         }
	    }   
	function UpdateClick()
		    {
		        <%if intParentID = 0 then  %>
					document.Form1.btnUpdate.click();
				<%End If%>    	
		    }	     

	function Close()
		{
			window.close(); 
		}
		    
	function pLoad()
	    {
	        <%
                If intParentID = 0 AND Not Page.IsPostBack Then
                    Response.Write("   jsSetWindowPosition(700, 450, true);" & vbNewLine)
			    End If
            %>    
	    }    
	</script>
    </div>
		<form id="Form1"  method="post" runat="server">
			<table cellSpacing="0" cellPadding="0" width="100%" border="0">
				<%if intParentID = 0 then %>
					<tr class="GroupHead" height="20">
					    <td colspan="5">&nbsp;Mandatory Enclosure(s) <%=Iif(Trim(strContextString)="",""," for " & Trim(strContextString))%></td>
					    <td align="right">
							<input id="btnClose" class="InputTopButton" onclick="javascript:Close()" type="button" value="Exit" name="btnClose" />&nbsp;
						</td>
					</tr>
				<%End if %>	
				    <tr>
				        <td colspan="4">&nbsp;
				            <% If lblErrorMsg.Visible Then %>
			                <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			                <% End If %>
			            </td>
					    <td noWrap align="right"  valign="middle" colspan="2">&nbsp;
					    <%if intmode <> 0 then %>
						    <input id="btnAddEncl" class="InputButtonBorder XXSmall" style="WIDTH: 36px; HEIGHT: 18px" type="button" value="Add" onclick="javascript:EnclouserDtlAdd(30)" name="btnAddEncl" />&nbsp;
						    &nbsp;
						    <%if intParentID = 0 And dtEnclosure.rows.count > 0 then %>    
			                    <input type="button"  name="btnShowUpdate" id="btnShowUpdate" value="Update" class="InputButtonBorder XXSmall" onclick="UpdateClick()" style="WIDTH: 60px; HEIGHT: 20px" />&nbsp;
			                <%End if %>	   
			            <%End if %>	     
						</td>
				    </tr>
								
			</table>
	        <table cellspacing="0" cellpadding="1" width="100%" border="0">
			
				<tr>
					<td colspan="7" class="BorderLeft BorderRight BorderBottom">
						<table cellspacing="0" cellpadding="1" width="100%" border="0">
							<tr>
								<td class="silver Bold XXSmall" align="center" valign="middle">&nbsp;Type</td>
								<td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">Title</td>
								<td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">Date & Time <br> of Upload</td>
								<td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">View</td>
								<td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">Date & Time <br> of File</td>
								<td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">Approve</td>
								<td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">Date of Approval</td>
								<td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">Approved By</td>
								
								
								<%If intMode <> 0 Then %>
								<td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">Remove
									<%if dtEnclosure.rows.count > 1 then %>
									<br>
									<input type="checkbox" id="chkEncAll" name="chkEncAll" value="1" onclick='checkAll()' />
									<%end if %>
									
								<%end if%>
								</td>
								<%
								    Dim i As Integer, strEnclTypeDescr, strEnclDtlAnchor, strValue1,strValue As String
							strValue = ""
							for i = 0 to dtEnclosure.rows.count - 1
								        strEnclDtlAnchor = "javascript:EnclDtlEdit(" & Chr(34) & dtEnclosure.Rows(i).Item("pRowID") & Chr(34) & "," & Chr(34) & dtEnclosure.Rows(i).Item("EnclType") & Chr(34) & ")"
								        Response.Write("<tr>")
								        '-- File Type--------------------------------------
								        
								        Response.Write("<td valign=top class='BorderLeft BorderBottom'>")
								        Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & Replace(dtEnclosure.Rows(i).Item("EnclFileType"), "'", "&#39;") & " &nbsp;</A>")
								        Response.Write("</td>")
								
								        '-- Title Column ---------------------------------------
								        Response.Write("<td valign=top class='BorderLeft BorderBottom'>")
								        Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & Replace(dtEnclosure.Rows(i).Item("Title"), "'", "&#39;") & " &nbsp;</A>")
								        'Response.write("<input id='txtComments' name='txtComments' type='text' maxLength='200' value='" & Replace( dtEnclosure.rows(i).item("Title"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='InputNoBorder' style='width:100%' >")
								        Response.Write("</td>")
								
								        '-- Upload Date----------------------------------------     
								        Response.Write("<td valign=top class='BorderLeft BorderBottom'>")
								        Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & dtEnclosure.Rows(i).Item("UploadDt") & "&nbsp;</A>")
								        Response.Write("</td>")
								        
								        '-- View Column ---------------------------------------
								        Response.Write("<td nowrap align=left class='BorderLeft BorderBottom BorderRight' valign=top nowrap width='1%'>")
								        If Trim(dtEnclosure.Rows(i).Item("ImageName")) <> "" Then
								            If Trim(dtEnclosure.Rows(i).Item("FileIcon")) <> "" Then
								                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtEnclosure.Rows(i).Item("FileIcon"))
								            Else
								                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
								            End If
								            ' strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/Enclousers/" & Trim(dtEnclosure.Rows(i).Item("ImageName"))
								            
								            ' following line is added in place of previous commented line to support alternate path of Output and community folder, 
								            ' Added by Mohit on 24 Jun 2015 for Indian Inc
								            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
								                "DownloadFile.aspx?FileName=Output/Enclousers/" & Trim(dtEnclosure.Rows(i).Item("ImageName")) & "&PathToken=" & _
								                Trim(dtEnclosure.Rows(i).Item("ImagePathID"))& "&DownloadFileTitle=" & Trim(dtEnclosure.Rows(i).Item("Title"))+"."+Trim(dtEnclosure.Rows(i).Item("ImageExtn"))
								            
								            
								            Response.Write("<IMG style='CURSOR: pointer' alt='View Attachment' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>")
								        End If
								        Response.Write("&nbsp;</td>")
								        
								        '-- File Date----------------------------------------     
								        Response.Write("<td valign=top class='BorderLeft BorderBottom'>")
								        Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & dtEnclosure.Rows(i).Item("FileDate") & "&nbsp;</A>")
								        Response.Write("</td>")
								        
								        '-- Approve------------------------------------------     
								        Response.Write("<td nowrap valign=top align=center class='BorderLeft BorderBottom'>")
								        Response.Write("<input type='checkbox' name='chkApprove' id='chkApprove' " & IIf(dtEnclosure.Rows(i).Item("Approve") = 0, "", "Checked") & " value = " & dtEnclosure.Rows(i).Item("pRowId") & " onclick='ApproveClick()'>")
								        Response.Write("</td>")
								        
								        '-- Approve Date----------------------------------------     
								        Response.Write("<td nowrap valign=top class='BorderLeft BorderBottom'>")
								        Response.Write("<input type='text' name='txtApproveDate' id='txtApproveDate' readonly class='InputNoBorder AncHomePage XXSmall' value='" & dtEnclosure.Rows(i).Item("ApproveDate") & "'>")
								        Response.Write("</td>")
								        
								        '-- Approved By----------------------------------------     
								        Response.Write("<td nowrap valign=top class='BorderLeft BorderBottom BorderRight'>")
								        Response.Write("<input type='text' name='txtApprovedBy' id='txtApprovedBy' readonly class='InputNoBorder AncHomePage XXSmall' value='" & dtEnclosure.Rows(i).Item("ApprovedBy") & "'>")
								        Response.Write("<input type='hidden' id='hdUserID' name='hdUserID' />")
								        Response.Write("</td>")
								        
								        '--- Remove CheckBox -------------------------
								        If intMode <> 0 Then
								            Response.Write("<td valign=top align=center class='BorderRight BorderBottom'>")
								            Response.Write("<input type='checkbox' name='chkRemEncl' id='chkRemEncl' " & IIf(dtEnclosure.Rows(i).Item("RemoveFlag") = 0, "", "Checked") & " value='" & dtEnclosure.Rows(i).Item("pRowId") & "'>")
								            Response.Write("</td>")
								        End If
								        Response.Write("<input type='hidden' name='hdpRowID' id='hdpRowID' value='" & dtEnclosure.Rows(i).Item("pRowId") & "'>")
								        Response.Write("</tr>")
								        strEnclTypeDescr = dtEnclosure.Rows(i).Item("EnclType")
							next
							%>
							</tr>
						</table>
					</td>
				</tr>
  			</table>
  			<input type="submit" name="btnUpdate" id="btnUpdate" value="Update" runat="server" style="Width: 0px; Height: 0px" />
			<input type="hidden" id="hdPageNo" name="hdPageNo" />
			<input type="hidden" id="hdEnclValues" name="hdEnclValues" />
			<input type="hidden" id="hdUserID" name="hdUserID" />
		</form>
	</body>
</HTML>
