<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SystemDictionaryConfigEntry" CodeFile="SystemDictionaryConfigEntry.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <form id="Form1" method="post" enctype="multipart/form-data" runat="server">
    <asp:ScriptManager ID="scmFeedBack" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>

    <div id="divErrorMsg" runat="server" style="border: thin solid Red; visibility: hidden; background: white" onclick="javascript:CloseError()">
        <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red">Could not Update Caption Detail !!!</asp:Label>
    </div>
    <ajaxToolkit:AlwaysVisibleControlExtender ID="divErrorMsg_AlwaysVisibleControlExtender"
        runat="server" TargetControlID="divErrorMsg">
    </ajaxToolkit:AlwaysVisibleControlExtender>

    <%
        Dim strTableWidth As String
        'strTableWidth = "800px"
        strTableWidth = "100%"
       
        Response.Write("<table cellspacing='0' cellpadding='1' width='" & strTableWidth & "' align='center' border='0'>")
        Response.Write("<tr class='silver Bold' style='height:22'>")
        Response.Write("<td noWrap align='left' colspan='2' class='GroupHomeDropDown'>&nbsp;Dictionary")
    %>
    <td nowrap align='left'>
        &nbsp; Search
        <input type="text" id="txtSearch" name="txtSearch" class="InputText" style="width: 150px; height: 20px" runat="server" />
        <input type="submit" id="btnSearchGo" name="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px" value="Go" runat="server" />
    </td>
    
    <%
        Response.Write("<td noWrap align='right' valign='middle'>")
        Response.Write("<a class='questions' href='javascript:GoToPageByID(0, " & intTotalPages & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")'>")
        Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>")
        Response.Write("</td>")

        Response.Write("<td noWrap align='left' valign='middle'>")
        If intTotalPages > 0 Then
            If intSelectedPage > 0 Then
                Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px;' />")
            End If
            If intSelectedPage < intTotalPages - 1 Then
                Response.Write("&nbsp;<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px;' />")
            End If
        End If
        Response.Write("</td>")
        
        Response.Write("<td noWrap align='left'>&nbsp;")
        If intMode > 0 Then Response.Write("<a class='questions' href='javaScript:SetColumn()'>Language</a>&nbsp;")
        Response.Write("</td>")
        
        Response.Write("<td noWrap align='left'>")
        If intMode > 0 Then
            Response.Write("<a class='questions' href='javaScript:SetAttributeByID(" & Chr(34) & btnDownloadSheet.ClientID & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "click" & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>")
            Response.Write("Download</a>&nbsp;")
        End If
        Response.Write("</td>")
       
        Response.Write("<td noWrap align='left'>&nbsp;")
        If intMode > 0 Then
         %>         
        <input id='inpfileup' type='file' runat='server' name='inpfileup' class='InputButtonBorder XXSmall' onchange='UploadFile()' style='width:70px; height: 20px' />&nbsp;
        <%     
        End If
        Response.Write("</td>")
        Dim strImagePath As String
        strImagePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/"
        
        Response.Write("<td noWrap align='left'>&nbsp;")
        If intSelectedColPage > 0 Then
            Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<img src='" & strImagePath & "move_first.gif' alt ='Previous' style='cursor:pointer' onclick='ChangeColIndex(" & "7" & ")' />&nbsp;&nbsp;&nbsp;")
        End If

        If intSelectedColPage < intTotalColPages - 1 Then
            Response.Write("&nbsp;<img src='" & strImagePath & "move_last.gif' alt ='Next' style='cursor:pointer' onclick='ChangeColIndex(" & "1" & ")' />&nbsp;")
        Else
            intColspan = IIf(dtHdr.Rows.Count Mod 2 > 0, 6, 3)
        End If
        Response.Write("</td>")
        
        Response.Write("</tr>")
        Response.Write("<tr>")
        Response.Write("<td colspan='10' align='left' valign='top' class=''>")
        DisplayDictionaryConfiguration()
        Response.Write("</td>")
        Response.Write("</tr>")
            
        Response.Write("</table>")
    %>
    <input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='<%= intSelectedPage %>' />
    <input type='hidden' id='hdPageSize' name='hdPageSize' value='<%= intPageSize %>' />
    <input type='hidden' id='hdSelectedCol' name='hdSelectedCol' value='<%= intSelectedColPage %>' />
    <input type="submit" id="btnPageReload" name="btnPageReload" value="Refresh" runat="server" style="display: none; width: 0; height: 0" />
    <input type='submit' id='btnDownloadSheet' name='btnDownloadSheet' style='width: 0px; height: 0px; visibility: hidden' value='' runat='server' />
    <input id='btnUpload' style='WIDTH: 0px; HEIGHT: 0px; visibility: hidden' type='submit' value='Upload' name='btnUpload' runat='server' />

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
    </form>
</body>
</html>
