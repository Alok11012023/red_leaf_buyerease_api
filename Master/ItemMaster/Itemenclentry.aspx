<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Itemenclentry" CodeFile="Itemenclentry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEncl" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="javascript:pload()" leftmargin="1" topmargin="1" rightmargin="1" bottommargin="4"> 
    <div runat="server">
        <script language="javascript">
		
		function CallSubmit()
	        {
		        if("<%=Trim(strpRowID)%>" == "" && IsBlank(document.Form1.inpfileup.value)) 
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
			
		function back()
			{
				//window.opener.document.Form1.submit();
				window.close();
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
		
		function pload()		
		    {
			    if(<%=intSaveSuccess%> == 1)
				    {
				        if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnUpdate != null)
						    window.opener.document.Form1.btnUpdate.click();
					    back();
				    }
		    }
		
			
    	</script>
    </div>
		<form id="Form1" method="post" encType="multipart/form-data" runat="server" >
			<input type="hidden" id="hidsub" name="hidsub">
		    <table cellSpacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" >Enclousers 
					</td>
					<td nowrap align="right" colspan="3">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:back()"
							type="button" value="Exit" name="btnBack" /> &nbsp;
					</td>
				</tr>
				<tr>
				<%If cboFileType.visible Then %>
				    <td align="left" nowrap class="BorderLeft BorderRight BorderTop" width="50px">FileType&nbsp;
				    </td>
				     <td nowrap align="left"  class="BorderTop" >&nbsp;
				        <asp:dropdownlist id="cboFileType" runat="server" Height="22" Width="200px" Font-Names="Verdana, Arial"
							Font-Size="XX-Small" ></asp:dropdownlist>&nbsp;
					</td>
				<%Else %>
				    <td align="left" nowrap colspan='2' class="BorderLeft" >&nbsp;</td>
				<%End If %>
				    <td align="right" colspan="2" nowrap valign ="middle" class="BorderRight ">
						<input id="btnUpload" class="InputButtonBorder XXSmall" style="width: 50px; height: 20px" type="submit" value="Update" name="btnUpload" runat="server" />
					</td>
				</tr>
				<tr>
				   <td align="left" nowrap valign="middle"  class="BorderLeft BorderRight BorderBottom BorderTop" width="1%">Title&nbsp;</td>
				    <td align="left"  colspan="<%=Iif(inpfileup.Visible,2,3)%>" nowrap valign="middle"  class="BorderTop BorderBottom">
				       <%Response.Write("<input id='txtTitle' name='txtTitle' type='text' maxLength='50' value='" & Replace(dtEnclosure.Rows(0).Item("Title"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' />")%> 
					</td>
                    <%If inpfileup.Visible Then %>
					    <td align="left" nowrap valign="middle" class="BorderTop BorderRight BorderBottom" width='1%'>
						    <input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall" onchange='putfilepath()' style="width:75px; height: 20px" />&nbsp;
					    </td>
    				<%End If %>
				</tr>

                <tr>
                <%				
				    Response.Write("<td align='left' nowrap class='BorderLeft BorderRight BorderTop' width='50px'>")
                    If strContextType ="11" Then
                         Response.Write("Show In Transaction &nbsp;")
                    Else If strContextType ="71" Then
                        Response.Write("Send As Mail &nbsp;")
                    End If
				    Response.Write("</td>")
                    Response.Write("<td rowspan=2 valign=middle align=left class='BorderTop BorderRight BorderBottom'>")
                    Response.Write("<input type=checkbox id=chkNumVal1 name=chkNumVal1 " & IIf(intMode > 0, "", "disabled") & " " & IIf(inumVal > 0, "checked", "") & "  value='1'>")
                    
                    Response.Write("</td>") %>
				</tr>

				<tr>
					<td align="center"  nowrap valign="middle"  colspan="4" class="BorderPageBottom">
					<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
				</tr>
			</table>
		</form>
	</body>
</HTML>
