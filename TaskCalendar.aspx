<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TaskCalendar"
    CodeFile="TaskCalendar.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu"
    TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar"
    TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server" >
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
        <%--<style>
   .fcbutton {
	/* force height to include the border and padding */
	-moz-box-sizing: border-box;
	-webkit-box-sizing: border-box;
	box-sizing: border-box;

	/* dimensions */
	margin: 0;
	height: 3.1em;
	padding: 0 .6em;

	/* text & cursor */
	font-size: 1em; /* normalize */
	white-space: nowrap;
	cursor: pointer;
	border: 1px solid;
	border-top-left-radius: 4px;
	border-bottom-left-radius: 4px;
	border-top-right-radius: 4px;
	border-bottom-right-radius: 4px;
	background-color: #f5f5f5;
	background-image: -moz-linear-gradient(top, #ffffff, #e6e6e6);
	background-image: -webkit-gradient(linear, 0 0, 0 100%, from(#ffffff), to(#e6e6e6));
	background-image: -webkit-linear-gradient(top, #ffffff, #e6e6e6);
	background-image: -o-linear-gradient(top, #ffffff, #e6e6e6);
	background-image: linear-gradient(to bottom, #ffffff, #e6e6e6);
	background-repeat: repeat-x;
	border-color: #e6e6e6 #e6e6e6 #bfbfbf;
	border-color: rgba(0, 0, 0, 0.1) rgba(0, 0, 0, 0.1) rgba(0, 0, 0, 0.25);
	color: #333;
	text-shadow: 0 1px 1px rgba(255, 255, 255, 0.75);
	box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.2), 0 1px 2px rgba(0, 0, 0, 0.05);
}
	/* Firefox has an annoying inner border */
=======
<head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
    <%--<style>
   .fcbutton {
	/* force height to include the border and padding */
	-moz-box-sizing: border-box;
	-webkit-box-sizing: border-box;
	box-sizing: border-box;

	/* dimensions */
	margin: 0;
	height: 3.1em;
	padding: 0 .6em;

	/* text & cursor */
	font-size: 1em; /* normalize */
	white-space: nowrap;
	cursor: pointer;
	border: 1px solid;
	border-top-left-radius: 4px;
	border-bottom-left-radius: 4px;
	border-top-right-radius: 4px;
	border-bottom-right-radius: 4px;
	background-color: #f5f5f5;
	background-image: -moz-linear-gradient(top, #ffffff, #e6e6e6);
	background-image: -webkit-gradient(linear, 0 0, 0 100%, from(#ffffff), to(#e6e6e6));
	background-image: -webkit-linear-gradient(top, #ffffff, #e6e6e6);
	background-image: -o-linear-gradient(top, #ffffff, #e6e6e6);
	background-image: linear-gradient(to bottom, #ffffff, #e6e6e6);
	background-repeat: repeat-x;
	border-color: #e6e6e6 #e6e6e6 #bfbfbf;
	border-color: rgba(0, 0, 0, 0.1) rgba(0, 0, 0, 0.1) rgba(0, 0, 0, 0.25);
	color: #333;
	text-shadow: 0 1px 1px rgba(255, 255, 255, 0.75);
	box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.2), 0 1px 2px rgba(0, 0, 0, 0.05);
}
	/* Firefox has an annoying inner border */
>>>>>>> .r1660
.fcbutton::-moz-focus-inner { margin: 0; padding: 0; }
        </style>--%>
</head>
<body onload="pLoad()" style="margin: 0 0 0 0">
    <div runat="server">
        <script type="text/javascript" language="javascript">
      



         function ShowCSTree(jCSID, jCSType, jCSReverse) {
            ShowTree(jCSID, jCSReverse);

            objEx =  GetObjectByID('ex' +jCSID);
            if(objEx == null ) return;
            
            var jCSShow = GetDisplayStyle(objEx);
            objEx = GetObjectByID('ancCaption' +jCSID);
            if(objEx != null ) objEx.style.fontWeight = (jCSShow ? 'bold' : 'normal');

            objEx = GetObjectByID('txtCSCost' +jCSType);
            if(objEx != null ) objEx.style.fontWeight = (jCSShow ? 'bold' : 'normal');
            
        }
       function callSubmit()
       {        
         if (!VPOFeedBack_Save()){  
         return false;
         }
             return true; 
        }
          
        
         


    function Close()
			{
				window.close();
			}
     function pLoad()
			{
				if(<%=Iif(blnRefresh,1,0)%>==1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnRefresh != null) 
				    window.opener.document.Form1.btnRefresh.click();
				
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
						
				if(<%=intCloseMe%>==1)	window.close();

                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(940, screen.availHeight - 20, true);" & vbNewLine)
	                End If
                %>
			}
       
       
//Help For VPO End

        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <div id="dvImgLoad" style="display:none; position:absolute; background-color:White; margin-left:-72px;-moz-box-shadow: 0 0 30px 5px #999;
-webkit-box-shadow: 0 0 30px 5px #999; margin-top:-46px;  left:50%; top:50%">
        <asp:Image ImageUrl="~/sysImages/LoadingGif.gif" runat="server" style="margin:1px;" ID="imgLoad" name="imgLoad" />
    </div>
    <table cellpadding="1" cellspacing="0" width="100%" border="0">
        <!--==================================Top Header=============================================================-->
        <tr class='GroupHead' height='26'>
            <td nowrap align="left" colspan="5">
                <a id="Top" class='GroupHead'>&nbsp;<%= strPageHeading%></a>
            </td>
            <td nowrap align="right">
                <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton"
                    style="width: 60px; height: 20px" onclick="javascript:Close()" />&nbsp;
            </td>
        </tr>
        <!--==================================Button Header=============================================================-->
        <!--==================================Button Header=============================================================-->
        <% If lblErrorMsg.Visible Then%>
        <tr>
            <td align="left" colspan="6" valign="top">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
                <input id="btnReload" class="InputButtonBorder XXSmall" style="width: 0px; height: 0px;
                    display: none;" type="submit" value="" name="btnReload" runat="server" />
                <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh'
                    style='width: 0px; height: 0px; visibility: hidden' />
            </td>
        </tr>
        <%End If%>
        <!--========== Calander Header Start==========================================================================-->
        <tr>
            <td align="center" colspan="6" valign="top" class="BorderLeft BorderBottom">
                <%
             
                    Calendar_HTML()
             
                %>
                <div id='TASKCALDIV' name='TASKCALDIV'>
                </div>
            </td>
        </tr>
        <!--========== Calander Header End============================================================================-->
    </table>
    <%
        Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
        Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
        Response.Write("<input type='hidden' name='hdTaskCalendar_Save' id='hdTaskCalendar_Save' />")
        Response.Write("<input type='hidden' name='hdTaskCalendar_User' id='hdTaskCalendar_User' value='-1' />") ' (-1) = All
        Response.Write("<input type='hidden' name='hdTaskCalendar_CalType' id='hdTaskCalendar_CalType' value='0' />") ' (0) = Monthly
    %>
    <table cellpadding="0" cellspacing="0" width="100%" border="0">
        <tr>
            <td colspan='2' class='NinePx'>
                &nbsp;
            </td>
        </tr>
        <tr>
            <td class="BorderPageBottom silver XXSmall Italic" height="20">
                &nbsp;<%=strAuditLog%>&nbsp;
            </td>
            <td class="BorderPageBottom silver XXSmall Italic" align="right">
                <%Response.Write("All dates are in dd/MMM/yyyy Format&nbsp;</font> ")%>
            </td>
        </tr>
    </table>
    <input type="hidden" name="hdStatus" id="hdStatus" />
    <input type="hidden" id="hdCancelReason" name="hdCancelReason" value="" />
    <input type='hidden' name='txtSelectClaimSettleText' id='txtSelectClaimSettleText'
        value='' />
    <input type='hidden' id='txtSelectClaimSettleID' name='txtSelectClaimSettleID' value='' />
    <input type='hidden' id='txtSelectClaimSettlePOID' name='txtSelectClaimSettlePOID'
        value='' />
    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px;
        visibility: hidden;" type="button" value="Go" name="btnSearchGo" runat="server" />
    <!-- ----------------------------------------------------------------------- -->
    <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" Height="170px"
        Width="200px" WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"
        ToolTipDateFormat="dd-MM-yyyy" VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/"
        UseEmbeddedVisualStyles="true" CultureInfo="en-US" ClientOnAfterClose="HideC1Calendar">
    </cal1:C1Calendar>
    <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True"
        OnEscPressedClose="True">
        <CaptionButtons>
            <CollapseExpandButton Visible="False"></CollapseExpandButton>
            <CloseButton Visible="True"></CloseButton>
            <Icon Visible="False"></Icon>
            <MaximizeButton Visible="False"></MaximizeButton>
            <MinimizeButton Visible="False"></MinimizeButton>
            <PinButton Visible="False"></PinButton>
            <ReloadButton Visible="False"></ReloadButton>
        </CaptionButtons>
        <ContentTemplate>
            <br />
            <table width='100%'>
                <tr>
                    <td align="center">
                        Month:
                    </td>
                    <td align="center">
                        <select id='cboMonth' name='cboMonth' class='InputBorder questext2' style='width: 50px;
                            font-size: x-small; height: 22px;'>
                            <option value='0'>Jan</option>
                            <option value='1'>Feb</option>
                            <option value='2'>Mar</option>
                            <option value='3'>Apr</option>
                            <option value='4'>May</option>
                            <option value='5'>Jun</option>
                            <option value='6'>Jul</option>
                            <option value='7'>Aug</option>
                            <option value='8'>Sep</option>
                            <option value='9'>Oct</option>
                            <option value='10'>Nov</option>
                            <option value='11'>Dec</option>
                        </select>
                    </td>
                    <td>
                        Year:
                    </td>
                    <td align="center">
                        <input type="text" id='TxtYear' name='TxtYear' value='' onchange='return TXTValidYear();'
                            maxlength='4' class='InputBorder questext2' style='width: 50px; font-size: x-small;
                            height: 17px;' />
                    </td>
                </tr>
                <tr>
                    <tr>
                        <td align="center" colspan='4'>
                            <div id='DivValidation' name='DivValidation' class='questext2' style='width: 100%;
                                color: Red; font-size: x-small;'>
                            </div>
                        </td>
                    </tr>
                    <td align="center" colspan='4'>
                        <br />
                        <button id='BTNSEARCH' name='BTNSEARCH' type='button' class='T_Cal_BTN_S' onclick='MonthChange();'>
                            Submit</button>
                        <button id='BTNCLOSE' name='BTNCLOSE' type='button' class='T_Cal_BTN_S' onclick='CloseC1Window();'>
                            Close</button>
                    </td>
                </tr>
            </table>
        </ContentTemplate>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
