<%@ Page Language="VB" AutoEventWireup="false" CodeFile="SamplingTnA.aspx.vb" Inherits="BuyerEaseBH.SamplingTnA" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server" >
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat ="server" rel="stylesheet" type="text/css"/>
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
     <script type="text/javascript" language="javascript">
    function OpenActivityTemplateHelp(sActivityCalendarType) {
	        var sBaseMaterialID, sSearchOn;

	        sBaseMaterialID = GetValueByID('hdTnaTemp'); 
            sSearchOn = "ISNULL(Tna.BaseMat,'') in ('"+ sBaseMaterialID +"','') And Tna.ActivityCalendarType="+ sActivityCalendarType +"";

	        if(sActivityCalendarType > 0) {
			        jsOpenHelp('229', 'hdSTTna', 'hdSTTnaID', '', sSearchOn, -1, 1);
		        }
	        else {
	            jsOpenHelp('229', 'hdTna', 'hdTnaID', '', sSearchOn, -1, 1);
	        }
        }
       </script>
       <form id="Form1" method="post" runat="server">
       <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
        <table cellspacing='0' cellpadding='2' width='100%' border='0'>
                <%
                    If intParentID = 0 Then
                        Response.Write("<tr class='GroupHead' height='20'>")
                        Response.Write("<td colspan='5'>&nbsp;" & IIf(Trim(strContextString) = "", "Activity Calendar", Trim(strContextString)) & "</td>")
                        Response.Write("<td align='right'>")
                        Response.Write("<INPUT id='btnClose' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' name='btnClose'>&nbsp;")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                    End If
                    DisplaySRHeader()
                 %>

                <!--====== T & A ==================================================================================-->
                <tr style="height:26">
                    <td align='left' colspan='4' valign='bottom'>&nbsp;
                        <asp:label id='lblErrorMsg' Runat='server' Font-Bold='False' Font-Size='XX-Small' ForeColor='Red'></asp:label>
                    </td>
                    <td colspan='2' align='right' valign='bottom'>
                            <%
                                Response.Write("<input type='button' name='btnSamplingTnA_AddRow' id='btnSamplingTnA_AddRow' onclick='SamplingTnA_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
                                Response.Write("<input type='hidden' name='hdSamplingTnA_AddRowDs' id='hdSamplingTnA_AddRowDs' />")
                                Response.Write("<input type='hidden' name='hdSamplingTnA_AddRowID' id='hdSamplingTnA_AddRowID' />")
                                Response.Write("<input type='hidden' name='hdSamplingTnA_Save' id='hdSamplingTnA_Save' />")
                                If blnTarget Then
                                    Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Add' onclick='SamplingTnA_OpenActivityHelp()' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px'/>&nbsp;")
                                End If
                            %>

                        <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" style='Width: 60px; HEIGHT: 20px' type= "submit" value="Update" runat="server" tabindex ='71' />
                        <%
                            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                                Response.Write("<input type='button' id='btnPrint' name='btnPrint' value='Print' onclick='jsCallMasterForm(" & Chr(34) & "REPORTVIEWER" & Chr(34) & "," & Chr(34) & "SAMPLETNA" & Chr(34) & "," & Chr(34) & strSRID & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px'/>&nbsp;")
                            End If
                        %>
                        
                    </td>
                </tr>
                <tr>
                    <td colspan="6" valign="top" class="BorderLeft BorderBottom">
                        <table id="SamplingTnA_Table" name="SamplingTnA_Table" width="100%" cellpadding="2" cellspacing="0" border="0" bordercolor="silver">
                        </table>
                    </td>
                </tr>
                <!--===============================================================================================-->
            </table>
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
			Height="170px" Width="200px" 
			WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
			VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
			UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
			ClientOnAfterClose="HideC1Calendar">
	    </cal1:C1Calendar>
        </form>
	</body>
</html>

