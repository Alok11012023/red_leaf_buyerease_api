<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ImageEntry" CodeFile="ImageEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrImageEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="javascript:pload()" leftmargin="0" topmargin="0" rightmargin="0" bottommargin="0">
    <div runat="server">
    <script language="javascript">
		
		function CallSubmit()
	        {
		        if("<%=Trim(dtImage.Rows(0).Item("ImageRowID"))%>" == "" && IsBlank(document.Form1.inpfileup.value)) 
			        {
				        alert("Please specify the file to upload");
				        document.Form1.inpfileup.focus();
				        return false;
			        }
		        if(IsBlank(document.Form1.txtTitle.value)) 
			        {
				        alert("Please specify the Image Title");
				        document.Form1.txtTitle.focus();
				        return false;
			        }
		        return true;
	        }

		function putfilepath()
			{
			    var i, xFile, xst;
			    if(!IsBlank(document.Form1.inpfileup.value) && IsBlank(document.Form1.txtTitle.value))
			        {
			            xFile = document.Form1.inpfileup.value;
			            xst = xFile.split('\\');
			            xFile = xst[xst.length-1];
			            xst = xFile.split('.');
			            for(i=0, xFile='';i<xst.length-1;i++) xFile += ( IsBlank(xFile) ? '' : '.') + xst[i];
				        document.Form1.txtTitle.value = xFile;
				    }
			}			
			
		function back()
			{
				window.close();
			}

		function pload()		
		    {
			    if(<%=intSaveSuccess%> == 1)
				    {
				        if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnSubmit != null)
						    window.opener.document.Form1.btnSubmit.click();
					    window.close();
				    }

				<%
                    If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(560, screen.availHeight - 80, true); " & vbNewLine)
                    End If
				%>
		    }
		
			
    	</script>
    </div>
		<form id="Form1" method="post" encType="multipart/form-data" runat="server" >
			<input type="hidden" name="hidsub" id="hidsub">
		    <table cellSpacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="3">
					    <%
					        Response.Write("Images - " & Trim(strContextString))
                            Response.Write("&nbsp;<span class='GroupHead Bold'><sup>" & IIf(dtImage.Rows(0).Item("Status") = "20", "Approved", IIf(dtImage.Rows(0).Item("Status") = "50", "Archieve", IIf(dtImage.Rows(0).Item("Status") = "65", "Cancel", ""))) & "</sup></span>")
					    %>
					</td>
					<td nowrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnBack" /> &nbsp;
					</td>
				</tr>

				<%If lblErrorMsg.Visible Then%>
				    <tr>
					    <td align="center"  nowrap valign="middle"  colspan="4">
					        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					    </td>
				    </tr>
				<%End If %>

				<tr>
				   <td align="left" nowrap valign="middle"  class="BorderLeft BorderRight BorderBottom BorderTop" width="1%">Title&nbsp;</td>
				    <td align="left"  colspan="<%=Iif(inpfileup.Visible,2,3)%>" nowrap valign="middle"  class="BorderTop BorderBottom">
				       <%Response.Write("<input id='txtTitle' name='txtTitle' type='text' maxLength='50' value='" & Replace(dtImage.Rows(0).Item("Title"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' />")%> 
					</td>
                    <%If inpfileup.Visible Then %>
					    <td align="left" nowrap valign="middle" class="BorderTop BorderRight BorderBottom" width='1%'>
						    <input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall" onchange='putfilepath()' style="width:70px; height: 20px" />&nbsp;
					    </td>
    				<%End If %>
				</tr>
				<tr>
				   <td class="BorderLeft BorderBottom" width="1%">&nbsp;</td>
				    <td align="left"  colspan="2" nowrap valign="middle"  class="BorderBottom questions">
				       <%Response.Write("<input id='chkDefault' name='chkDefault' type='checkbox' value=1 " & Iif(dtImage.Rows(0).Item("SRImageRowID")=dtImage.Rows(0).Item("ImageRowID")," checked ","") & " " & IIf(intMode > 0, "", " disabled ") & " />")%> 
				        Show on the Home Page
					</td>
				    <td align="right" nowrap valign="middle" class="BorderRight BorderBottom" width='1%'>
					    <input id="btnUpload" class="InputButtonBorder XXSmall" style="width: 66px; height: 20px" type="submit" value="Upload" name="btnUpload" runat="server" />&nbsp;
				    </td>
				</tr>
                <%
    				Response.Write("<tr><td class='BorderLeft BorderRight FourPX' colspan='4'>&nbsp;</td></tr>")
    				Response.Write("<tr><td align='center' valign='middle'  class='BorderLeft BorderRight BorderBottom' colspan='4'>")
				        Dim strValue, strImageFileName As String
  				        If Trim(dtImage.Rows(0).Item("ImageName")) <> "" Then
  				            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
	                            & "SRImage\" & Trim(dtImage.Rows(0).Item("ImageName"))
  				            strImageFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
  				                & "/Output/SRImage/" & Trim(dtImage.Rows(0).Item("ImageName"))
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                             "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                             "&Width=400&Height=400"
                        Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' onclick='window.open(" & Chr(34) & strImageFileName & Chr(34) & ")' style='cursor:pointer'>")
  				        End If
    				Response.Write("</td></tr>")
			    %>


			</table>
		</form>
	</body>
</HTML>
