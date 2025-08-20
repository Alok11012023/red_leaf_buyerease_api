<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ModuleDashboard" CodeFile="ModuleDashboard.aspx.vb" %>
<%@ Reference Control="~/UserControl/ReportUserControl.ascx" %>
<%@ Reference Control="~/UserControl/ReportUserControlNew.ascx" %>
<%@ Reference Control="~/UserControl/HTMLReportNew.ascx" %>
<%@ Reference Control="~/UserControl/HTMLReport.ascx" %>
<%@ Reference Control="~/UserControl/LinkUserControl.ascx" %>
<%@ Reference Control="~/UserControl/GraphViewControl.ascx" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
        <script src="JQuery/jquery-1.11.2.js" type="text/javascript"></script>
        <script src="JQuery/CommonJQuery.js" type="text/javascript"></script>

	</head>
	<body  style="margin: 0 0 0 0">
    <div runat="server">
        <script language="javascript" type"text/javascript">
        var ToReplaceInURL='';
        var GURL=''
            function OpenWindow(url) {

                var Index =url.indexOf('##TODAY');
                while (Index >0) {
                
                    url = FindAndReplaceDates(url, Index + 7,'##TODAY');
                    Index =url.indexOf('##TODAY',Index+7);
                }
             
                var Index = url.indexOf('##HELP');
                if (Index > 0) {
                    GURL = url;
                    FindAndReplaceDates(url, Index + 6, '##HELP');
                }
                else {

                    GURL = '';
                    
                window.open(url);
                }
                

            
              
            
            }
            function FindAndReplaceDates(strUrl, startIndex, Type) {

                var strToReplace = "";
                
                var Tocheck = strUrl.substring(startIndex,startIndex+ 1);
               
                while (strToReplace.indexOf('##') <0 ) {
                    startIndex += 1;
                    strToReplace += Tocheck;
                    Tocheck = strUrl.substring(startIndex, startIndex+1);
                  
                }
                
                strToReplace = Type + strToReplace;
                ToReplaceInURL = strToReplace;
                var EqStr = strToReplace.replace('##', '').replace('##', '');

                if (Type == '##TODAY') {
                  
                    strUrl = strUrl.replace(strToReplace, EvalueateDateExpression(EqStr));
                    return strUrl;
                }
                else
                    strUrl = strUrl.replace(strToReplace, OpenHelpAndReplaceValue(EqStr));
              
            
               
            }

            function OpenHelpAndReplaceValue(Expression) {
              
                var HelpID = Expression.substring(4, Expression.length);
                
                window.open("helps/HelpForm.aspx?HelpNo="+HelpID+"&IdField=hdHelpReturnID&TextField=txtHelpChoosen&TextAlso=T&SearchOn=","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
            }
            function CallEntry()
            {
                var xId = document.getElementById("hdHelpReturnID");
                if (xId == '') return;
                GURL = GURL.replace(ToReplaceInURL, xId.value);
               var y= document.getElementById("hdAfterHelpURL");
               y.focus();
                OpenWindow(GURL);

            
            }


           
            function DateAdd(timeU, byMany, dateObj) {
                var millisecond = 1;
                var second = millisecond * 1000;
                var minute = second * 60;
                var hour = minute * 60;
                var day = hour * 24;
                var year = day * 365;
                var month = day * 30;

                var newDate;
                var dVal = dateObj.valueOf();
                switch (timeU) {
                    case "ms": newDate = new Date(dVal + millisecond * byMany); break;
                    case "s": newDate = new Date(dVal + second * byMany); break;
                    case "mi": newDate = new Date(dVal + minute * byMany); break;
                    case "h": newDate = new Date(dVal + hour * byMany); break;
                    case "d": newDate = new Date(dVal + day * byMany); break;
                    case "M": newDate = new Date(dVal + month * byMany); break;
                    case "y": newDate = new Date(dVal + year * byMany); break;
                }
                return newDate;
            }
            function formatDateToString  (formatDate, formatString) {
                if (formatDate instanceof Date) {
                    var months = new Array("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec");
                    var yyyy = formatDate.getFullYear();
                    var yy = yyyy.toString().substring(2);
                    var m = formatDate.getMonth();
                    var mm = m < 10 ? "0" + m : m;
                    var mmm = months[m];
                    var d = formatDate.getDate();
                    var dd = d < 10 ? "0" + d : d;

                    var h = formatDate.getHours();
                    var hh = h < 10 ? "0" + h : h;
                    var n = formatDate.getMinutes();
                    var nn = n < 10 ? "0" + n : n;
                    var s = formatDate.getSeconds();
                    var ss = s < 10 ? "0" + s : s;

                    formatString = formatString.replace(/yyyy/i, yyyy);
                    formatString = formatString.replace(/yy/i, yy);
                    formatString = formatString.replace(/mmm/i, mmm);
                    formatString = formatString.replace(/mm/i, mm);
                    formatString = formatString.replace(/m/i, m);
                    formatString = formatString.replace(/dd/i, dd);
                    formatString = formatString.replace(/d/i, d);
                    formatString = formatString.replace(/hh/i, hh);
                    formatString = formatString.replace(/h/i, h);
                    formatString = formatString.replace(/nn/i, nn);
                    formatString = formatString.replace(/n/i, n);
                    formatString = formatString.replace(/ss/i, ss);
                    formatString = formatString.replace(/s/i, s);

                    return formatString;
                } else {
                    return "";
                }
            }


            function OpenPage(url)
             {
               window.location = url;

            }
            function HelpValueChanged() 
            {
                alert('Help selected function called');
            }
            function helpUserControlChanged(ID, ClientID, strID, strValue) {
                alert(ID);
                alert(ClientID);
                alert(strID);
                alert(strValue);
            
            
            }
 function EvalueateDateExpression(Expression) { 
                var Today =  new Date();
                var resultDate ;
                var ToAdd = Expression.substring(Expression.length - 1, Expression.length)
                var number = Expression.substring(5, Expression.length-1)
               
                resultDate = DateAdd(ToAdd, number, Today);
             
                var returnDate = formatDateToString(resultDate, "<% Response.Write(iif(CommonFxn.User.UserPreferences("DateFormat")=1,"dd/MM/yyyy","MM/dd/yyyy")) %>");
          
                return returnDate;
            }
   function OpenMailForm() {
          var url= "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>";
          window.open(url + '/Helps/MailHelpForm.aspx', "_blank", "toolbar=no, location=no, directories=no, status=no, menubar=no, scrollbars=no, resizable=no, copyhistory=no, left=200,top=200, width=450, height=200", 0);
     }
  function descrip(desc){

       document.getElementById(desc).style.display='block';
       } 

    function descrip1(desc1) {
    document.getElementById(desc1).style.display='none';
    }

    function printReport(printBtn)
    {
        var newWindow = window.open();
        newWindow.document.body.innerHTML = printBtn.parentElement.parentElement.parentElement.parentElement.parentElement.innerHTML;
        newWindow.print();
        newWindow.close();
    }
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <table width='100%' border='0' cellpadding='0' cellspacing='0'>
            <%
			    ' ===== Top Band ===============================================
                ' ----- Header -------------------------------------------------
                If CommonFxn.User.DashboardView > 0 And Val(CommonFxn.SystemValues.Item("Version")) > 2 Then
                    FrontObject.GetHeaderSelection("ModuleDashboard", True, "ModuleDashboard")
                    FrontObject.GetHeaderNewsSelection("ModuleDashboard", True, sModuleName)
                End If
                'Response.Write("<tr>")
                'Response.Write("<td colspan='3' width='100%' align='left' valign='top'>")
                'LoadModuleData(Request("ModuleID"))
                'Response.Write("</td>")
                'Response.Write("</tr>")
                %>

            <asp:ScriptManager runat=server ID="scmdtTohtml" EnablePageMethods=true></asp:ScriptManager>
            
            <table width=100% >
                        <tr>
            <td  align=center valign=middle>
            <Table border=0 width=100% cellpadding="0" cellspacing="0">
                <%If lblDescription.Visible Then%>
                <tr>
                    <td width=1%>&nbsp;</td>
                    <td width="99%" align="justify"><asp:Label runat="server" ID="lblDescription" Visible="false" CssClass="questext2"></asp:Label></td>
                    <td width=1%>&nbsp;</td>
                </tr>
                <%End If%>
                <tr> <td colspan="2" class="FourPX">&nbsp; </td> </tr>
            </Table>
            </td>
            </tr>

            <tr>
             <%If (Request("ModuleID") = "515") Then%>
              <td><table  width="100%" style="border:1px solid black">
             <%End If%> 
            
            <td  align=center valign="top" class='Minheight' >
                             <asp:Table runat=server ID="tblContent" Width="80%" BorderStyle=Solid BorderWidth=0 >
            </asp:Table>
            </td>
            <%If (Request("ModuleID") = "515") Then%>
            <td align="center" valign="top"   id="Agent" runat="server">
                    <div class="vertical-line">
                    <asp:Table runat="server"  ID="tblAgent">
                    </asp:Table></div>
                </td>
           <%End If%> 
            </tr>
            </table>
             <%If (Request("ModuleID") = "515") Then%>
              </td>
            <%End If%> 
            <br />

<%
    
    
    
    ' ===== Footer =================================================
    FrontObject.GetFooterSelection("ModuleDashboard", dtFormConfig.Select("IsApplicable > 0").Length > 0, False, dtFormConfig.Select("Substring(ContentID,1,2) = 'CS' And IsApplicable > 0").Length > 1,False)
    ' ==============================================================
    %>
</table>
	        <input type='button' name="ancLogout" id="ancLogout" value='Logout' runat="server" class="AncHomePage" style="height:0; width:0; visibility:hidden" />
            <input type='hidden' id='hdHelpReturnID' name ='hdHelpReturnID' value='' />
            <input type='text' id='hdAfterHelpURL' name ='hdAfterHelpURL' value=''  style=" width:0px; height:0px" />
            <input type='text'  style=" width:0px; height:0px" id='txtHelpChoosen' name= 'txtHelpChoosen' onfocus='CallEntry()' value='' />

            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="False" OnEscPressedClose="True">
        <CaptionButtons>
            <CollapseExpandButton Visible="False"></CollapseExpandButton>
            <CloseButton Visible="True"></CloseButton>
            <Icon Visible="False"></Icon>
            <MaximizeButton Visible="False"></MaximizeButton>
            <MinimizeButton Visible="False"></MinimizeButton>
            <PinButton Visible="False"></PinButton>
            <ReloadButton Visible="False"></ReloadButton>
        </CaptionButtons>
    </cw1:C1Window>

		</form>
	</body>
</html>
