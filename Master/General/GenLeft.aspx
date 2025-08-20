<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GenLeft" CodeFile="GenLeft.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrGenLeft" runat="server">
 <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
		<style> BODY {background-color: white}
	TD {font-size: x-small; font-family: Verdana, Arial; text-decoration: none; white-space:nowrap;}
	A {text-decoration: none; color: #605109; Font-Weight: Bold; Font-Size: 11px}
		</style>
		<script src="../../Scripts/JavaScripts.js"></script>
		<script src="TreeScripts/auxilary.js"></script>
		<script src="TreeScripts/basic.js"></script>
</head>
	<body topmargin="0" onload="pload()">
    <div runat="server">
    <script>
USETEXTLINKS = 1  
STARTALLOPEN = 0
HIGHLIGHT = 0
PERSERVESTATE = 1
USEICONS = 0
linkindex=0
BUILDALL = 1
var arrIds=new Array();

function insFld(parentFolder, childFolder) 
	{ 
		var newObj;
		var lindex;
		//alert(parentFolder);
		newObj =parentFolder.addChild(childFolder) 
		lindex=linkindex+1;
		linkindex++;
		return newObj 
	} 
	function LoadRight(jGenID,jMainID,jpRowID,jLoop, jPriv) 
			{
				if(jGenID=='')
					{
	
					}
				else
					{
						var jtxtSearch = '';
						if(parent.GenRight.document.Form1 != null && parent.GenRight.document.Form1.txtSearch != null)
							jtxtSearch = parent.GenRight.document.Form1.txtSearch.value;
						var objGen;
						objGen  = eval("document.ft.Gen" + jGenID + (IsBlank(jMainID) ? "" : "_" + jMainID) );
						if(objGen!= null) objGen.focus();
						parent.GenRight.location = "GenRight.aspx?GenID="+jGenID+"&MainID="+jMainID+"&pRowID=<%=strpRowID%>&GenTypeID=<%=strGenTypeID%>&OptionID=<%=strOptionID%>&Privilege="+jPriv+"&OpenMode=<%=intOpenMode%>&SearchString=" + jtxtSearch;
					}	
			}	

	function pload()
		{
			var folderObj;
			docObj = findObj(1);
			docObj.forceOpeningOfAncestorFolders();
			//clickOnLink(1,docObj.link,'GenRight'); 
			<%
				''Response.Write("document.ft.Gen" & strGenID & Iif(Trim(strMainID)="","","_" & strMainID) & ".focus();" & vbnewline)
			%>
		}

<%
	Filltree()
%>

		</script>
    </div>
		<form name="ft" method="">
			<TABLE WIDTH="100" cellSpacing="0" cellPadding="0" border="0">
				<TR>
					<TD colspan="3">
						<A href=""></A>
					</TD>
				</TR>
			</TABLE>
			<script>initializeDocument()</script>
			<noscript>
				User Profile authntication needs you to enable JavaScript in your browser.
			</noscript>
			<BR>
		</form>
	</body>
</HTML>
