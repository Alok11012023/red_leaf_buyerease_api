<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Statistics" CodeFile="Statistics.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrstatistics" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()"  style="margin-left:0;margin-right:0;margin-top:0;margin-bottom:0">
<div runat="server">
<script language ="javascript">

	function ShuffleMe()
		{ 
			window.open('StatDrill.aspx?OptionID=<%=strOptionID%>&CommunityID=<%=strCommunityID%>&StatID=<%=strStatisticsID%>&CellData=<%=intCellData%>',"_blank","toolbars=no, status=yes, scrollbars=yes");
		}	
	function DownloadEmailMe(jReportMode)
			{ 
			//MoreCriteria=DEL0001514&MoreCriteriaDs=Bangladesh
			   window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/Statistics.aspx?StatisticsID=<%=strStatisticsID%>&OptionID=<%=strOptionID%>&LevelID=<%=intLevelID%>&MoreCriteria=<%=strMoreCriteria%>&MoreCriteriaDs=<%=strMoreCriteriaDs%>&setDefValue=<%=strSelectionCriteria%>&SetText=<%=strSetTextValue%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=&ReportMode="+jReportMode);
			}		
	
	function changeVal(jSelVal)
			{ 
			//alert(jSelVal)
		        window.location = 'Statistics.aspx?StatisticsID=<%=strStatisticsID%>&OptionID=<%=strOptionID%>&CellData='+jSelVal+'&CommunityID=<%=strCommunityID%>';
		     }

	function PrintMe()
			{ 
				document.Form1.btnShuffle.style.visibility = "hidden";
				document.Form1.btnPrint.style.visibility = "hidden";
				document.Form1.btnDownLoad.style.visibility = "hidden";
				document.Form1.btnClose.style.visibility = "hidden";
				document.Form1.btnEmail.style.visibility = "hidden";
				document.Form1.btnDownLoadDoc.style.visibility = "hidden";
			
				if(document.Form1.CellData != null)
				document.Form1.CellData.style.visibility = "hidden";
				
				
				window.print();
				document.Form1.btnShuffle.style.visibility = "";
				document.Form1.btnPrint.style.visibility = "";
				document.Form1.btnDownLoad.style.visibility = "";
				document.Form1.btnClose.style.visibility = "";
				document.Form1.btnEmail.style.visibility = "";
				document.Form1.btnDownLoadDoc.style.visibility = "";
				
				if(document.Form1.CellData != null)
				document.Form1.CellData.style.visibility = "";

			}
			
		function DrillDown(jRowData, jRowDataDescr, jColData, jColDataDescr, jOpenWhat)
			{ 
			
				if(jOpenWhat==1)
					//window.open('DttoHtml.aspx?ParamInfo=<%=Iif(strStatisticsID="CS","001","002")%>&OptionID=<%=strOptionID%>&CommunityID=<%=strCommunityID%>&setDefValue='+jColData+'&SetText='+jColDataDescr+'&SearchID=hdParam&SearchText=hdParamText&SearchGo=');
					window.open('DttoHtml.aspx?ParamInfo=<%=strRepId%>&OptionID=<%=strOptionID%>&CommunityID=<%=strCommunityID%>&setDefValue='+jColData+'&SetText='+jColDataDescr+'&SearchID=hdParam&SearchText=hdParamText&SearchGo=');
				else
					parent.location = 'Statistics.aspx?StatisticsID=<%=strStatisticsID%>&OptionID=<%=strOptionID%>&CommunityID=<%=strCommunityID%>&LevelID=<%=intLevelID+1%>&MoreCriteria='+jRowData+'&MoreCriteriaDs='+jRowDataDescr;
			}		

		function CloseMe()
			{ 
				window.close();
			}		

		function pload()
			{ 
				if( "<%=Trim(strDownloadFile)%>" != "") window.open("<%=Trim(strDownloadFile)%>");
			}		
    </script>
</div>
    <form id="Form1" method="post" runat="server">
	<%
		If intReportMode <= 5 Then 
			FormatReport(0)
		End If						
	 %>			
    </form>

  </body>
</html>
