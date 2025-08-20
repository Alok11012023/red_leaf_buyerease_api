<%@ Page Language="VB" AutoEventWireup="false" Inherits="BuyerEaseBH.CancellationReason" CodeFile="CancellationReason.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">

<head runat ="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
 		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
    <body style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">   
         <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
        <table cellpadding='2' cellspacing='0' border='0' align="center" width="90%">
            <%		
                Dim intLoopCount As Integer
                Dim strValue as String
                strValue=""
                
                 
                Response.Write("<tr class='GroupHead' style='height:22'><td colspan='2'>&nbsp;")
                If Trim(strGenID) = "365"  or Trim(strGenID) = "375"  then
                    Response.Write("<a class='GroupHead' style='cursor:pointer' onclick='javascript:jsCallMasterForm(" & Chr(34) & strGenID & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" & IIf(Not IsNothing(DicCapFxn), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~109"), "Set Status Change Reason") & "</a>")
                Else If Trim(strGenID)="340" Or Trim(strGenID)="345" then
                    Response.Write("<a class='GroupHead' style='cursor:pointer' onclick='javascript:jsCallMasterForm(" & Chr(34) & strGenID & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>Set Cancellation Reason</a>")
                Else If Trim(strGenID)="343" then
                    Response.Write("<a class='GroupHead' style='cursor:pointer' onclick='javascript:jsCallMasterForm(" & Chr(34) & strGenID & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>Set Re-Continuation Reason</a>")
                End If
                
                '---------------------------------------------------------------------------------------------
                Response.Write("</td></tr>")

                For intLoopCount = 0 To dtCancelReason.Rows.Count - 1
                    Response.Write("<tr>")
                    Response.Write("<td nowrap align='right' width='1%' valign='top' class='BorderLeft'>")
                    Response.Write("<input type='radio' name='rdCancelReason' id='rdCancelReason_" & intLoopCount & "' " & IIf(Trim(dtCancelReason.Rows(intLoopCount).Item("pGenRowID")) = Trim(strCancelID), "checked", "") & " value='" & dtCancelReason.Rows(intLoopCount).Item("pGenRowID") & "' onclick=SetCancelReason(" & intLoopCount & ") />")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td align='left' width'99%' valign='top' class='BorderRight questext2'>")
                    if dtCancelReason.Rows.Count > 1 Then Response.Write("<a class='questext' href=javascript:SetCancelReason(" & intLoopCount & ") >")
                    Response.Write(dtCancelReason.Rows(intLoopCount).Item("MainDescr") & "</a>")
                    If Trim(dtCancelReason.Rows(intLoopCount).Item("pGenRowID")) = "" Then
                        Response.Write("&nbsp;<input id='txtCancelReason' name='txtCancelReason' type='text' maxLength='100' value='" & Replace(Trim(strCancelDs), "'", "&#39;") & "' " & IIf(Trim(strCancelID) = "", "", " disabled ") & " class='InputBorder questions' style='width:250px' />")
                    End If
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                Next
                displayDate()  'Date in Case of Cancel/Rework or Continue/Discontinue  From Item and Sample
                DisplayCheckBox() 'Check Box in Sample
                    
                Response.Write("<tr><td colspan='2' align='center' class='BorderTop NinePX'>&nbsp;</td></tr>")
                Response.Write("<tr><td colspan='2' align='center'>")
                If Val(strGenID) > 360 Then
                    strValue = IIf(Not IsNothing(DicCapFxn), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~110"), "Change Status")
                ElseIf Val(strGenID) = 343 Then
                    strValue = "Re-Continue"
                Else
                    strValue = "Cancel"
                End If
                Response.Write("<input type='button' id='btnOk' name='btnOk' value='" & strValue & "' onclick='SubmitCancelReason()' class='InputButtonBorder XXSmall' style='Width: 100px; HEIGHT: 20px'/>&nbsp;") 
                If Val(strGenID) > 360 Then
                    strValue = IIf(Not IsNothing(DicCapFxn), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~113"), "Do Not Change")
                ElseIf Val(strGenID) = 343 Then
                    strValue = "Do Not Re-Continue"
                Else
                    strValue = "Do not Cancel"
                End If
                Response.Write("<input type='button' id='btnCancel' name='btnCancel' value='" &  strValue & "' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputButtonBorder XXSmall' style='Width: 130px; HEIGHT: 20px'/>&nbsp;")
                Response.Write("</td></tr>")
            %>                        
        </table>
        <input type="hidden" id="hdCancelReasonID" name="hdCancelReasonID" value="<%=Trim(strCancelID) %>"/>

        <!-- Calender ----------------------------->
        <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
            Height="170px" Width="200px" 
            WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
            VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
            UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
            ClientOnAfterClose="HideC1Calendar">
        </cal1:C1Calendar>
        <!----------------------------------------->
    </form>
</body>
</html>
