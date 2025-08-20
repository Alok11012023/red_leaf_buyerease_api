<%@ Page Language="VB" AutoEventWireup="false" CodeFile="PMTrackerList.aspx.vb" Inherits="BuyerEaseBH.PMTrackerList" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPMTrackerList" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin-bottom :0; margin-left :0; margin-right :0; margin-top :0">
<div runat="server">
<script type="text/javascript" language="javascript">
          
        function Close()
            {
	            window.close();
            }
        
        function PrintMe()
            {
                if (document.Form1.btnFilter != null) document.Form1.btnFilter.style.visibility = "hidden"
				if (document.Form1.btnPrint != null) document.Form1.btnPrint.style.visibility = "hidden";
				if (document.Form1.btnbck != null) document.Form1.btnbck.style.visibility = "hidden";
							
				window.print();
				
				if (document.Form1.btnFilter != null) document.Form1.btnFilter.style.visibility = "";
				if (document.Form1.btnPrint != null) document.Form1.btnPrint.style.visibility = "";
				if (document.Form1.btnbck != null) document.Form1.btnbck.style.visibility = "";
			}
        
        function Criteria()
			{
			    parent.location = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=<%=strRepoID%>&OptionID=<%=strOptionID%>&setDefValue=<%=FrontObject.FixURL(strSelectionCriteria,False)%>&SetText=<%=FrontObject.FixURL(strSetText,False)%>&SearchID=<%=strSearchID%>&SearchText=<%=strSearchText%>&SearchGo=&MoreCriteria=<%=strMoreCriteria%>&intDisplayCol=";			
			}
			        
        function CallForm(jRowID, jDtlID, jType)
	        {
	            if (jType == "PMENTRY")       // PM Entry
	                {
	                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PMTracker/PMEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"");
	                    //parent.location = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PMTracker/PMEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"";
	                }
	            else
	                {
	                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PMTracker/PMActivityEntry.aspx?OptionId=<%=strOptionID%>&HdrID="+jRowID+"&RowID="+jDtlID+"&Mode=<%=intMode%>");
	                    //parent.location = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PMTracker/PMActivityEntry.aspx?OptionId=<%=strOptionID%>&HdrID="+jRowID+"&RowID="+jDtlID+"&Mode=<%=intMode%>";
	                }    
	        }
  	
		function pload()
		    {

		    }	
    </script>
</div>
    <form id="Form1" method='post' runat='server'>
        <table cellspacing="0" cellpadding="0" width="100%" border="0">
            <tr class='GroupHead ' style="height:24px">
                <td colspan='2' style="font-size:small">&nbsp;<%=Replace(Trim(strReportHeading),"'","&#39;") %></td>
                <td noWrap align="right" colspan='2' >
                <%If intEntryMode > 1 Then %>
                    <input type="button" id="btnFilter" name="btnFilter" value="Filter" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px; font-size:small" onclick="javascript:Criteria()"/>&nbsp;
                <%End If%>

                    &nbsp;&nbsp;
                    <input type="button" id="btnPrint" name="btnPrint" value="Print" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px; font-size:small" onclick="javascript:PrintMe()"/>&nbsp;
                    &nbsp;&nbsp;
                    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px; font-size:small" onclick="javascript:Close()"/>&nbsp;
                    
				</td>

            </tr>
            <tr style="height:24px">
                <td colspan='4' valign='bottom' align='Left' class='questions' ><%="As on " & Format(Now, "MMM/dd/yyyy hh:mm tt") %>&nbsp;
                </td>
            </tr>
        </table>
            <%
                FillGrid()
                
            %>
            
            <table cellspacing="0" cellpadding="0" width="100%" border="0">
                
                <tr>
                    <td colspan='6'>&nbsp;</td>
                </tr>
            </table>
            
    </form>
</body>
</html>
