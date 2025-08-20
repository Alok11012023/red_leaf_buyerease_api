<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GenLeftN" CodeFile="GenLeftN.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrgenleftn" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">

	function LoadRight(jGenID,jMainID,jpRowID,jLoop, jPriv) 
			{
				if(!IsBlank(jGenID)) {
						var jtxtSearch = '';
						if(parent.GenRight.document.Form1 != null && parent.GenRight.document.Form1.txtSearch != null)
							jtxtSearch = parent.GenRight.document.Form1.txtSearch.value;
						// var objGen;
						// objGen  = eval("document.ft.Gen" + jGenID + (IsBlank(jMainID) ? "" : "_" + jMainID) );
						// if(objGen!= null) objGen.focus();
						parent.GenRight.location = "GenRight.aspx?GenID="+jGenID+"&MainID="+jMainID+"&pRowID=<%=strpRowID%>&GenTypeID=<%=strGenTypeID%>&OptionID=<%=strOptionID%>&Privilege="+jPriv+"&OpenMode=<%=intOpenMode%>&SearchString=" + jtxtSearch;
					}	
			}	

	function pload()
		{
                InitJS('GENLEFT', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
			<%
				''Response.Write("document.Form1.Gen" & strGenID & Iif(Trim(strMainID)="","","_" & strMainID) & ".focus();" & vbnewline)
			%>
		}

		</script>
    </div>
		<form id="Form1" method="post" runat="server">
            <%
                DisplayGenDefTree()
            %>
		</form>
	</body>
</HTML>
