<%@ Page Language="VB" AutoEventWireup="false" CodeFile="GenDetailUnitConversion.aspx.vb"
    Inherits="BuyerEaseBH.GenDetailUnitConversion" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrUnitConversion" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
    <script type="text/javascript" language="javascript">
        function OpenC1Window() {
            jsC1Window_Show(jRootPath + "/Helps/HelpFormUnitConversion.aspx?OptionID=301095000&GenID=050", 'Unit Conversion Help Form', 1, false, false, 550, 150);
        }
    </script>
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" runat="server">
    <div id="divUnitConversion" runat="server">
    </div>
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table style="left: 0px; position: absolute; top: 0px" cellspacing="0" cellpadding="2"
        width="100%" border="0">
        <tr class='<%=Iif(intOpenMode <> 1,"GroupHead","silver AncHomePage")%>'>
            <td nowrap align="left" colspan="3" height="22">
                &nbsp;<%=Left(trim(strheading),57) & Iif(Len(trim(strheading))>57,"...","")%>
            </td>
            <td valign="middle" nowrap align="right">
                &nbsp;
                <%If intOpenMode <> 1 Then%>
                <input name="btnbck" id="btnbck" class="InputTopButton" style="width: 46px; height: 22px"
                    onclick="javascript:CloseME()" type="button" value="Exit" />
                <%End If%>
                &nbsp;
            </td>
        </tr>
        <tr>
            <td valign="middle" nowrap align="left" width="1%">
                &nbsp;Search&nbsp;
            </td>
            <td valign="middle" nowrap align="left">
                <input id="txtSearch" name="txtSearch" class="inputText" style="width: 140px; height: 22px"
                    type="text" size="11" runat="server" />&nbsp;
                <input id="buttGo" name="buttGo" class="InputButtonBorder XXSmall" style="width: 24px;
                    height: 18px" type="button" value="Go" runat="server" />&nbsp;                    
            </td>            
            <td nowrap align='center'>
                <%
                    Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                    Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                    If intTotalPages > 1 And intSelectedPage > 0 Then
                        Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                        Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If

                    Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                    Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
                %>
                <input type='submit' id='btnPageReload' name='btnPageReload' runat='server' value='Refresh'
                    style='width: 0px; height: 0px; visibility: hidden' />
            </td>
            <td valign="middle" nowrap align="right">
                &nbsp;
                <% 
                    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
                        Response.Write("<input name='buttAdd' id='buttAdd' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Add' onclick='javascript:OpenC1Window();' />")
                                                                                                                                                                                          
                    End If
                %>
            </td>
        </tr>
        <%
            If Not IsNothing(UCTable) Then
                If UCTable.Rows.Count > 0 Then
                    ' ----- Initializing variables to implement rights					
                    Dim blnDelRight, blnEditDescription As Boolean
                    blnDelRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
                    blnEditDescription = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
                    ' ---- End Initializing variables to implement rights					
        %>
        <tr>
            <td colspan="5" align="left" valign="top">
                <table cellspacing="0" cellpadding="2" width="100%" border="0">
                    <tr>
                        <td class="silver BorderRightWhite questext2 Bold XXSmall" align="center" valign="middle">
                            &nbsp;Unit 1
                        </td>
                        <td class="silver BorderRightWhite questext2 Bold XXSmall" align="center" valign="middle">
                            &nbsp;Description
                        </td>
                        <td class="silver BorderRightWhite questext2 Bold XXSmall" align="center" valign="middle">
                            &nbsp;Unit 2
                        </td>
                        <td class="silver BorderRightWhite questext2 Bold XXSmall" align="center" valign="middle">
                            &nbsp;Action
                        </td>
                    </tr>
                    <%
                        Dim intIncr, intLoop, introw As Integer
                        Dim strValue1 As String
                        intIncr = 0
                        introw = (intSelectedPage * intPageSize)
                        For intLoop = introw To UCTable.Rows.Count - 1
                            If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                            Response.Write("<tr id='trGridDetails_" & intLoop + 1 & "' value='trGridDetails_" & intLoop + 1 & "'>")    
                            If Trim(UCTable.Rows(intLoop).Item("UnitID1")) <> "" Then
                                Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>" & "1 &nbsp;" & Replace(UCTable.Rows(intLoop).Item("Unit1"), "'", "&#39;") & "&nbsp;</td>")
                                Response.Write("<input type='hidden' name='hdUnit1ID_" & intLoop + 1 & "' id='hdUnit1ID_" & intLoop + 1 & "' value='" & Trim(UCTable.Rows(intLoop).Item("UnitID1")) & "' />")
                            End If
                            If Trim(UCTable.Rows(intLoop).Item("NumVal1")) <> "" Then
                                'Response.Write("<td align=right valign=top class='BorderRight BorderBottom'><input type='text' name='txtDescription' id='txtDescription_" & intLoop + 1 & "' " & IIf(blnEditDescription, " onblur='checkNumeric(this,0)' ", " readOnly ") & " onChange='javascript:jsUpdateUnitConversion(" & intLoop + 1 & ");' value='" & Format(UCTable.Rows(intLoop).Item("NumVal1"), "0.00##") & "' class='InputNoBorder questext2' style='width: 80px; text-align:right;' TabIndex='13' /> &nbsp;</td>")
                                Response.Write("<td align=right valign=top class='BorderRight BorderBottom'><input type='text' name='txtDescription' id='txtDescription_" & intLoop + 1 & "' onChange='javascript:jsUpdateUnitConversion(" & intLoop + 1 & ",this);' value='" & Format(UCTable.Rows(intLoop).Item("NumVal1"), "0.00##") & "' class='InputNoBorder questext2' style='width: 80px; text-align:right;' TabIndex='13' /> &nbsp;</td>")
                            End If
                            If Trim(UCTable.Rows(intLoop).Item("UnitID2")) <> "" Then
                                Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>" & Replace(UCTable.Rows(intLoop).Item("Unit2"), "'", "&#39;") & "&nbsp;</td>")
                                Response.Write("<input type='hidden' name='hdUnit2ID_" & intLoop + 1 & "' id='hdUnit2ID_" & intLoop + 1 & "' value='" & Trim(UCTable.Rows(intLoop).Item("UnitID2")) & "' />")
                            End If

                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/delete.png"
                            If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") Then
                                Response.Write("<td align=center valign=top class='BorderRight BorderBottom'> &nbsp;<img style='cursor: pointer' alt='Delete Row' title='Delete Row' src='" & strValue1 & "' onclick='javascript:jsDeleteUnitConversion(" & intLoop + 1 & ");' /></td>")
                            End If
                            Response.Write("&nbsp;</tr>")
                            intIncr = intIncr + 1
                        Next
                    %>
                </table>
            </td>
        </tr>
        <tr>
            
        </tr>
        <%End If%>
        <%End If%>
    </table>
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
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
