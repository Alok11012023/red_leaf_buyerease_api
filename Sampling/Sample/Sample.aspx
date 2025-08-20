<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Sample" CodeFile="Sample.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSample" runat="server">
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
		<style type="text/css"> BODY {background-color: white}
	    TD {font-size: x-small; font-family: Verdana, Arial; text-decoration: none; white-space:nowrap;}
	    A {text-decoration: none; color: black}
		</style>
		<script type="text/javascript" src="TreeScripts/auxilary.js"></script>
		<script type="text/javascript" src="TreeScripts/basic.js"></script>
</head>
	<body onload="pload()" style="margin-bottom:0;margin-left:0px;margin-right:0px;margin-top:0px">
    <div runat="server">
    <script type="text/javascript">
USETEXTLINKS = 1  
STARTALLOPEN = 0
HIGHLIGHT = 0
PERSERVESTATE = 0
USEICONS = 0
linkindex=0
BUILDALL = 1
var arrIds=new Array();

function insFld(parentFolder, childFolder) 
	{ 
		//alert();
		var newObj;
		var lindex;
		//alert(parentFolder);
		newObj =parentFolder.addChild(childFolder) 
		lindex=linkindex+1;
		linkindex++;
		return newObj 
	} 
<%
	Filltree()
%>

	
	function LoadRight(jGenID) 
			{
			}	

	function OpenSRE(jIdx,jForm)
			{
			    if(document.Form1.hdSRIDs == null) return;
			    
			    var jSRID = '';
			    if(document.Form1.hdSRIDs.length == null) 
			        jSRID = document.Form1.hdSRIDs.value;
			        else jSRID = document.Form1.hdSRIDs[jIdx].value;
			    if(jForm==1)
				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SamplingTnA.aspx?OptionId=<%=strOptionID%>&pRowID="+jSRID+"");
			        else
				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jSRID+"&Param=");
			}	

	function pload()
		{
		}

		</script>
    </div>
	<form id="Form1" method="post" runat="server">
			<table style="width:100%" cellspacing ='0' cellpadding='0' border="0">
				<tr>
					<td colspan="3">
						<A href=""></A>
					</td>
				</tr>
				<tr>
					<td colspan="3" align='center'>
			        <script type="text/jscript">initializeDocument()</script>
			        <noscript>
				    User Profile authntication needs you to enable JavaScript in your browser.
			        </noscript>
					</td>
				</tr>
			</table>
		</form>
	</body>
</html>
