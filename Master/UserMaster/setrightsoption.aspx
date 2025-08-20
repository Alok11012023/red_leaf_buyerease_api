<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SetRightsOption" CodeFile="SetRightsOption.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrsetrightsoption" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload='pload()' style="margin-left:0; margin-right:0; margin-top:0; margin-bottom:0">
    <div runat="server">
        <script type="text/javascript" language="javascript">
		
		function checkall()
		{
			var multi=document.Form1.chkhdr;
			var prog=document.Form1.chkRhdr;
			var obj=document.Form1.chkAll;
			var toprocess;
			var whichone;
			var i;
			if (multi != undefined)
				{
				    toprocess=multi;
				    whichone=1;
				}
				
			if 	(prog != undefined)
				{ 
				    toprocess=prog;
				    whichone=2;
				}

            if (toprocess != undefined)
                {
	                if (toprocess.length!=undefined)	 
	                        {
	                            for (i=0;i<toprocess.length;i++)	 
		                            {
			                            toprocess[i].checked=obj.checked;
			                            if (whichone==1)
				                            checkallM(toprocess[i])
			                            else
				                            checkallR(toprocess[i])
		                            }
                            }
			            else
			                {
					                toprocess.checked=obj.checked;
					                if (whichone==1) checkallM(toprocess)
					                else checkallR(toprocess)
			                }
                }
		
		}
		function checkallM(obj)
		{
			//alert(obj.value)
			for (i=0;i<document.Form1.hdMulti.length;i++)
			{
				
			if (document.Form1.hdMulti[i].value==obj.value && document.Form1.chkright[i].disabled==false)
				{
					document.Form1.chkright[i].checked=obj.checked;
					document.Form1.hdToSave[i].value=((obj.checked==true)?1:0)
				}
			}
		
		}
		function checkallR(obj)
		{
		//	alert(obj.value)
		for (i=0;i<document.Form1.hdProg.length;i++)
			{
			if (document.Form1.hdProg[i].value==obj.value && document.Form1.chkright[i].disabled==false)
				{
				document.Form1.chkright[i].checked=obj.checked;
				document.Form1.hdToSave[i].value=((obj.checked==true)?1:0)
				}
			}
		
		}
		function updateval(obj)
		{
		var j;
		var xParent;
			if(document.Form1.chkright.length!=null)
			{
				for(i=0;i<document.Form1.chkright.length;i++)
				{
				if (document.Form1.chkright[i]==obj)
					{
					document.Form1.hdToSave[i].value=((obj.checked==true)?1:0)
					if(document.Form1.hdProg[i].value.substring(7,9)=="00")
					{
						xParent=document.Form1.hdProg[i].value.substring(0,7)
						for (j=i;j<document.Form1.chkright.length;j++)
						{

							if (document.Form1.hdProg[j].value.substring(0,7)==xParent && document.Form1.hdMulti[i].value==document.Form1.hdMulti[j].value)
							{
								document.Form1.chkright[j].checked=obj.checked;
								document.Form1.hdToSave[j].value=((obj.checked==true)?1:0)
							}
						}
					}
					else
					{
						xParent=document.Form1.hdProg[i].value.substring(0,7);	
						if (obj.checked)
						{
							for (j=i;j>=0;j--)
							{
								if (document.Form1.hdProg[j].value.substring(0,7)==xParent && document.Form1.hdProg[j].value.substring(7,9)=='00' && document.Form1.hdMulti[i].value==document.Form1.hdMulti[j].value)
								{
									document.Form1.chkright[j].checked=obj.checked;
									document.Form1.hdToSave[j].value=((obj.checked==true)?1:0)
								}
							}						
						}
					}
					i=document.Form1.chkright.length;
					}
				}
			 }
			 else
			 {
				document.Form1.hdToSave.value=((obj.checked==true)?1:0)
			 }
		}
		
		function closeme()
			{
				window.close();
			}
		
		function pload()
			{
				
				if(<%=intAction%> == 1) window.close();
				
				if( document.Form1.chkhdr == null || document.Form1.chkRhdr == null) document.Form1.chkAll.style.visibility="hidden";

                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(" & 420 + (dtMultiplyWith.Rows.Count * 80) & ", screen.availHeight - 10, true);" & vbNewLine)
	                End If
                %>
			}
		
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table width="100%" border="0" cellspacing="0" cellpadding="2">
				<tr class="GroupHead" height="22">
					<td colspan="2" nowrap>&nbsp;User Profile&nbsp;</td>
					<td nowrap align="right">
						<input type="button" id="close" name="close" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="closeme()" />&nbsp;
					</td>
				</tr>
				
				<TR>
					<td class='BorderLeft BorderRight BorderBottom' nowrap width="2%">&nbsp;User Name&nbsp;</td>
					<td class='BorderBottom'><%=strUserName%>&nbsp;</td>
					<td class='BorderRight BorderBottom' nowrap align=right>
						<input type="button" id="btnSave" name="btnSave" value="Update" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 22px" runat="server" />&nbsp;
					</td>
				</tr>


			<%
				If Trim(strContactName) <> "" Then
					Response.Write("<TR>")
						Response.Write("<td class='BorderLeft BorderRight BorderBottom' nowrap>&nbsp;" & strContactTypeName & "&nbsp;</td>")
						Response.Write("<td class='BorderRight BorderBottom' colspan=2>" & strContactName & "&nbsp;</td>")
					Response.Write("</tr>")
				End If

				If Trim(strOptionName) <> "" Then
					Response.Write("<TR>")
						Response.Write("<td class='BorderLeft BorderRight BorderBottom' nowrap>&nbsp;Feature&nbsp;</td>")
						Response.Write("<td class='BorderRight BorderBottom' colspan=2>" & strOptionName & "&nbsp;</td>")
					Response.Write("</tr>")
				End If
				
				
				Response.Write("<TR><td class='BorderLeft BorderRight BorderBottom' colspan=3 nowrap>")
				DisplayOptionMatrix()
				Response.Write("</td></tr>")
					%>
			</table>
		</form>
	</body>
</html>
