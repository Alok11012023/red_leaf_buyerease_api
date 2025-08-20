<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SystemConfigEntryAddOn" CodeFile="SystemConfigEntryAddOn.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script language="javascript" language="javascript">
		
		function SaveDetails()
	        {
	            BuildString();
	            if(document.Form1.inpfileup != null && !IsBlank(document.Form1.inpfileup.value))
	                {
	                    document.Form1.btnUpdate.click();
                        return;
	                }

                ReturnToParent();
                return;
	        }
	        
	        
		function BuildString()
	        {
                var i, strAllHomePageNavString='';
                if(document.Form1.hdInfoType != null)
                    {
                        if(document.Form1.hdInfoType.length == null)
                                {
                                    strAllHomePageNavString = document.Form1.hdInfoDs.value
                                        + '~' + document.Form1.hdInfoType.value
                                        + '~' + document.Form1.txtInfo.value; 
                                }
                            else
                                { 
                                    for(i=0;i<document.Form1.hdInfoType.length;i++)
                                        {
		                                    strAllHomePageNavString += ( IsBlank(strAllHomePageNavString) ? "" : "|")
		                                        + document.Form1.hdInfoDs[i].value
		                                        + '~' + document.Form1.hdInfoType[i].value
		                                        + '~' + document.Form1.txtInfo[i].value; 
                                        }
                        }
                    }
                document.Form1.hdSaveDtl.value = strAllHomePageNavString;
	        }

		function putfilepath()
			{
			    if(document.Form1.txtInfo == null) return;
			    var jIdx = getInteger(document.Form1.hdBrowseIdx.value);
			    var i, xFile, xst;
			    if(!IsBlank(document.Form1.inpfileup.value))
			        {
			           xFile = document.Form1.inpfileup.value;
			           xst = xFile.split('\\');
			           xFile = xst[xst.length-1];
			           xst = xFile.split('.');
			           xFile = 'HomeImg<%=strConfigSubID%>.' + xst[xst.length-1];
				    }
			    if(document.Form1.txtInfo.length == null) 
				        document.Form1.txtInfo.value = xFile;
			        else
				        document.Form1.txtInfo[jIdx].value = xFile;
			}			
			
		function BrowseFile(jIdx)
			{
			    document.Form1.hdBrowseIdx.value = jIdx;
			    document.Form1.inpfileup.click();
			}			
			
        </script>
    </div>
		<form id="Form1" method="post" encType="multipart/form-data" runat="server">
		    <%
		        Response.Write("<table cellspacing='0' cellpadding='1' width='100%' align='center' border='0'>")
				
		        Response.Write("<tr height='22px'>")
		        Response.Write("<td nowrap colspan='4' align='left' class='silver SmallCaps Bold'>")
		        Response.Write("Add-on Info - " & Trim(strContextString))
		        Response.Write("</td>")
				Response.Write("</tr>")
            
		        Dim i As Integer
		        Dim strInfo, arrInfo(), arrRow(), strValue As String

		        strInfo = strURAddOnInfo
		        If Trim(strInfo) = "" Then strInfo = strAddOnInfo
		        If Trim(strInfo) <> "" And intSaveSuccess < 1 Then
		            arrInfo = strInfo.Split("|")
		            For i = 0 To arrInfo.Length - 1
		                arrRow = arrInfo(i).Split("~")
		                If arrRow.Length > 2 Then
		                    Response.Write("<tr>")
		                    Response.Write("<td noWrap width='20%' align='right' valign='top' class='BorderLeft questext2'>&nbsp;" & Trim(arrRow(0)) & ":&nbsp;</td>")

		                    Response.Write("<td noWrap width='60%' colspan='2' align='left' valign='top' class='questext2'>")
		                    Response.Write("<input type='hidden' id='hdInfoDs' name='hdInfoDs' value='" & Trim(arrRow(0)) & "' />")
		                    Response.Write("<input type='hidden' id='hdInfoType' name='hdInfoType' value='" & Trim(arrRow(1)) & "' />")
		                    Select Case Trim(arrRow(1))
		                        Case "C"
		                            Response.Write("<input id='txtInfo' name='txtInfo' type='text' maxLength='50' value='" & Replace(Trim(arrRow(2)), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:240px' />")
		                        Case "N"
		                            Response.Write("<input id='txtInfo' name='txtInfo' type='text' maxLength='10' value='" & Format(Val(arrRow(2)), "0") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputBorder questext2' style='width:100px' />")
		                        Case "F"
		                            Response.Write("<input id='txtInfo' name='txtInfo' type='text' maxLength='10' value='" & Format(Val(arrRow(2)), "0.00") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", " readonly ") & " class='InputBorder questext2' style='width:100px' />")
		                        Case "I"
		                            If Trim(arrRow(2)) <> "" Then
		                                If Trim(strURAddOnInfo) <> "" And UCase(Trim(arrRow(2).Split(".")(0))) = "HOMEIMG" & strConfigSubID Then
		                                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
		                                        & "" & Trim(arrRow(2))
		                                Else
		                                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
		                                        & "sysImages\HomeImages\" & Trim(arrRow(2))
		                                End If
		                                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
		                                    "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
		                                    "&Width=200&Height=200"
		                                Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' />")
		                            End If
		                            Response.Write("<input id='txtInfo' name='txtInfo' type='text' maxLength='50' value='" & Replace(Trim(arrRow(2)), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:120px; visibility: hidden' />")
		                    End Select
		                    Response.Write("</td>")

		                    Response.Write("<td noWrap width='20%' align='left' valign='top' class='BorderRight questext2'>&nbsp;")
		                    If Trim(arrRow(1)) = "I" And intMode > 0 Then
		                        %>
		                            <input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall" onchange='putfilepath()' style="width:70px; height: 20px" />&nbsp;
		                        <%
		                            Response.Write("<input type='hidden' id='hdBrowseIdx' name='hdBrowseIdx' value='" & i & "' />")
		                            ' Response.Write("<input type='button' name='btnBrowseImage' id='btnBrowseImage' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:BrowseFile()' value='Browse' />")
		                    End If
		                    Response.Write("</td>")
		                    Response.Write("</tr>")
		                End If
		            Next
		            ' =====================================================================================================

		            Response.Write("<tr>")
		            Response.Write("<td noWrap colspan='4' align='right' valign='top' class='BorderTop'>&nbsp;")
		            If intMode > 0 Then
		                Response.Write("<input type='button' name='btnSavePasswordPolicy' id='btnSavePasswordPolicy' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:SaveDetails()' value='Update' />")
		            End If
                        Response.Write("&nbsp;<input type='button' name='btnExit' id='btnExit' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') value='Exit' />")
		            Response.Write("</td>")
		            Response.Write("</tr>")
		        End If
		        
		        If lblErrorMsg.Visible Then
		            Response.Write("<tr>")
		            Response.Write("<td align='left' colspan='4' valign='top' class='BorderLeft BorderRight BorderBottom'>&nbsp;")
			    %>
				    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			    <%
			        Response.Write("</td>")
			        Response.Write("</tr>")
				End If 
			    Response.Write("</table>")
		    %>

            <input id='btnUpdate' style='WIDTH: 0px; HEIGHT: 0px' type='submit' value='Update' name='btnUpdate' runat='server' />
            <input type='hidden' id='hdSaveDtl' name='hdSaveDtl' value='<%=Replace(strURAddOnInfo, "'", "&#39;") %>' />
        </form>
	</body>
</html>
