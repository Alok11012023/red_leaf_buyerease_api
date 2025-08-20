<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TnACalendar" CodeFile="TnACalendar.aspx.vb" ValidateRequest="false" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
	<head runat ="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
		<link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
  	<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 

                <%
                    DisplayPOHeader()
                %>
            
                 <table cellspacing="0" cellpadding="0" width="100%" border="0">  
                     <%If mnuDocPrint.Visible Then%>  
                        <tr>
                            <td colspan="5" valign="top">   		
                                 <table cellpadding="0" cellspacing="0" width="100%" border="0">
                                     <tr class='yellow' style="height:26" valign="middle">
                                        <td width='30%'>&nbsp;</td>	
                                        <td width='40%' nowrap align="center"><center >
			                                <cc1:C1Menu ID="mnuDocPrint" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                                                ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                                             VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False" Width ="460px"/>
                                             </center>
                                        </td>	
                                        <td width='30%' align="right" class="FourPX">&nbsp;
                                        <%
                                            If Request("ActivityID") <> "" Then 
                                                'Response.Write("&nbsp;<input type='button' id='btnShowAll' name='btnShowAll' value='Show All Activities' onclick='return ShowAllAct()' class='InputButtonBorder XXSmall' style='Width: 120px; HEIGHT: 20px' tabindex ='76' />")
                                            End If
                                         %>
                                        &nbsp;</td>	
                                    </tr>
					            </table>
                            </td>
                        </tr>
                        <tr><td colspan="5" valign="top" class="FourPX">&nbsp;</td></tr>
                    <% end if  %>
                    
                 </table>
                 
                 <table cellspacing="0" cellpadding="0" width="100%" border="0">
                    <tr>
                        <td colspan="5" valign="top" class="BorderLeft BorderRight BorderBottom">
                            <table ID="TnACalendar_Table" name="TnACalendar_Table" width="100%" cellpadding="2" cellspacing="0" border="0" bordercolor="silver">
                            </table>
                        </td>
                    </tr>

                    <%If lblErrorMsg.Visible Then %>
			            <tr style="height:26">
			                <td align='left' colspan='5' valign='top' class='BorderLeft BorderRight BorderBottom'>&nbsp;
			                    <asp:label id='lblErrorMsg' Runat='server' Font-Bold='False' Font-Size='XX-Small' ForeColor='Red'></asp:label>
			                </td>
			            </tr>
			        <%End If %>
			        <tr>
			            <td nowrap width="1%" align="left" valign="middle" class="">
                            <cc1:C1Menu ID="mnuAddActivity" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                               ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                               VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
                             <!--input type='button' id='btnAdd' name='btnAdd' value='Add an Activity' onclick='AddActRow()' class='InputButtonBorder XXSmall' style='Width: 100px; HEIGHT: 20px' tabindex ='71' /-->
                        </td>
			            <td colspan="4" align="right" valign="middle" class="">
                            <!--input type="text" name="hdActHelp" id="hdActHelp" onfocus="AddActFromHelp()" style="width:0px;height:0px" />
                            <input type="hidden" name="hdActHelpID" id="hdActHelpID" />
                            <input type="hidden" name="hdActHelpMaterialString" id="hdActHelpMaterialString" /-->
                            <%
                                Response.Write("<input type='button' name='btnTnACalendar_AddRow' id='btnTnACalendar_AddRow' onclick='TnACalendar_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
                                Response.Write("<input type='hidden' name='hdTnACalendar_AddRowDs' id='hdTnACalendar_AddRowDs' />")
                                Response.Write("<input type='hidden' name='hdTnACalendar_AddRowID' id='hdTnACalendar_AddRowID' />")
                                Response.Write("<input type='hidden' name='hdTnACalendar_AddRowAddOnInfo' id='hdTnACalendar_AddRowAddOnInfo' />")
                                Response.Write("<input type='hidden' name='hdTnACalendar_Save' id='hdTnACalendar_Save' />")
                                Response.Write("<input type='hidden' name='hdTnACalendar_NotApplicable' id='hdTnACalendar_NotApplicable' />")

                                If btnUpdate.Visible Then
                                    Response.Write("<input id='btnUpdate1' name='btnUpdate1' class='InputButtonBorder XXSmall' type= 'button' value='Save T n A' onclick='ValidateTnA()' style='height:20px; width: 100px; margin-left: 4px; margin-right: 4px' tabindex ='72' />")
                                End If
                            %>		   
		                    <input id="btnRework" name="btnRework" class="InputButtonBorder XXSmall" type= "button" value="Re-Generate T n A" runat="server" style="height:20px; width: 100px" tabindex ='73' />
                            <%
                                If btnNotApplicable.Visible Then
                                    Response.Write("<input id='btnNotApplicable1' name='btnNotApplicable1' class='InputButtonBorder XXSmall' type= 'button' value='Not Applicable' onclick='TnACalendar_ActivityNotApplicable()' style='height:20px; width: 100px;' tabindex ='74' />")
                                End If
                                
                                If btnRevise.Visible Then
                                    Response.Write("&nbsp;<input type='button' id='btnReviseFeed' name='btnReviseFeed' value='Revise T n A' onclick='ReviseTnA()' class='InputButtonBorder XXSmall' style='Width: 100px; HEIGHT: 20px' tabindex ='76' />")
                                End If
                               
                            %>
			            </td>
			        </tr>
                    <tr id='trReviseNow' style="display: none">
                        <td colspan='5' align="right" valign="middle" class="questext2 Bold">
                                &nbsp;Please specify Revised TnA End Date:&nbsp;
                                <%
                                    Response.Write(FrontObject.GetC1DateTextHTML("txtRevisedTnAEndDt", "hdRevisedTnAEndDt", CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("EndDt"))))
						        %>
		                        <input id="btnRevise" name="btnRevise" class="InputButtonBorder XXSmall" type= "submit" value="Revise Now" runat="server" style="height: 20px; width: 100px" tabindex ='79' />
                        </td>
                    </tr>

                    <tr><td colspan="5" class="FourPX BorderLeft BorderRight">&nbsp;</td></tr>
                    
                    <%
                        Response.Write("<tr><td colspan='5' valign='top' class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold SmallCaps XXSmall'>&nbsp;Remarks&nbsp;</td></tr>")
                        Response.Write("<tr>")
                        Response.Write("<td colspan='5' valign='top' class='silver BorderLeftSilver BorderBottomSilver BorderRightSilver'>")
                        Response.Write("<textarea id='txtTnARemarks' name='txtTnARemarks' TabIndex='89' rows='5' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0 And blnIsTnAOwner, "", " readOnly ") & ">" & Replace(dtContextInfo.Rows(0).Item("TnARemarks"), "'", "&#039;") & "</textarea>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
				    %>  
                   
                </table>
    		    
                  <%--<input id="btnRegenerate" runat="server" name="btnRegenerate" style="width: 0px; height: 0px" type="button" value="" />--%>
            <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type= "submit" value="" runat="server" style="height:0px; width: 0px; display: none" tabindex ='890' />
            <input type='submit' id='btnRefreshFromChild' name='btnRefreshFromChild' style='visibility: hidden' />
            <input id='btnNotApplicable' name='btnNotApplicable' class='InputButtonBorder XXSmall' type= 'submit' runat="server" value=''  style='height:0px; width: 0px;' tabindex ='891' />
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
