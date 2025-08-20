<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.EnclNav" CodeFile="enclnav.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEnclNav" runat="server">
    <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
        <script type="text/javascript" language="javascript">

            function EnclouserDtlAdd(intEnclAction) {
                var jEnclType = '';
                if (intEnclAction == '30') EnclDtlEdit('', jEnclType);
            }

            function EnclDtlEdit(strprowid, ienclype) {
                var iMode = 1;
                var sParam = '<%=strContextID%>' + '|' + '<%=intIsMandatory %>';
                jsShowUploadExpress('<%=strContextType%>', sParam, '', '<%=strOptionID%>', 'btnRefresh', '', 'E');
            }

            function OpenEnclosureHelp(iIndex, sContextType) {
                var sWhere = " MainID = '" + sContextType + "' ";
                jsOpenHelp("80", "txtFileType_" + iIndex, "hdFileType_" + iIndex, "btnFileType_" + iIndex, sWhere);
            }

            function Update_Record(iIndex, iUpdateType) {
                //  0 -> EnclType; 1 -> Title; 2 -> Show In...
                var jReturnValue = '', sEnclosureID = '', sVal = '';
                if (AjaxObj == null) return;
                sEnclosureID = GetValueByID('hdEnclosureID_' + iIndex);
                switch (iUpdateType) {
                    case 0:
                        sVal = GetValueByID('hdFileType_' + iIndex);
                        break;
                    case 1:
                        sVal = GetValueByID('txtTitle_' + iIndex);
                        break;
                    case 2:
                        sVal = (getInteger(GetValueByID('hdApplicable_' + iIndex)) > 0 ? "0" : "1");
                        break;
                    default:

                }
                if (allTrim(sVal) == "") return;
                jReturnValue = AjaxObj.SaveDtlViaAjax(sEnclosureID, sVal, iUpdateType);
                if (jReturnValue != null || jReturnValue.value != '' || jReturnValue.value != null) {
                    sVal = GetValueByID('hdApplicable_' + iIndex);
                    if (iUpdateType == 2) {
                        //Checked
                        if (sVal > 0) {
                            SetValueByID('hdApplicable_' + iIndex, '', 0);
                            SetAttributeByID('imgApplicable_' + iIndex, 'Img', 'src', jRootPath + '/sysImages/unchecked.jpg');
                        }
                        //UnChecked
                        else {
                            SetValueByID('hdApplicable_' + iIndex, '', 1);
                            SetAttributeByID('imgApplicable_' + iIndex, 'Img', 'src', jRootPath + '/sysImages/checked.jpg');
                        }
                    }
                    return;
                }
            }

        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table cellspacing="0" cellpadding="1" width="100%" border="0">
        <%If intParentID = 0 Then%>
        <tr class="GroupHead" style="height: 20">
            <td colspan="5">
                &nbsp;Enclosure(s)<%=Iif(Trim(strContextString)="",""," for " & Trim(strContextString))%>
            </td>
            <td align="right">
                <input id="btnClose" class="InputTopButton" onclick="javascript:CloseME()" type="button"
                    value="Exit" name="btnClose" />&nbsp;
            </td>
        </tr>
        <%End If%>
        <tr>
            <td colspan="4">
                &nbsp;
                <% If lblErrorMsg.Visible Then%>
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:Label>
                <% End If%>
            </td>
            <td nowrap align="right" valign="middle" colspan="2">
                &nbsp;
            </td>
        </tr>
    </table>
    <table cellspacing="0" cellpadding="1" width="100%" border="0">
        <tr>
            <td colspan="7" class="BorderLeft BorderRight BorderBottom">
                <table cellspacing="0" cellpadding="1" width="100%" border="0">
                    <tr>
                        <td class="silver XXSmall Bold" align="center" valign="middle">
                            &nbsp;View
                        </td>
                        <td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">
                            Type
                        </td>
                        <td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">
                            Title
                        </td>
                        <%If InStr("__11__71__", "__" & Trim(strContextType) & "__") > 0 Then%>
                        <td nowrap class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">
                            <%  
                                If strContextType = "11" Then
                                    Response.Write("Show In Transaction &nbsp;")
                                ElseIf strContextType = "71" Then
                                    Response.Write("Send As Mail &nbsp;")
                                End If
                            %>
                        </td>
                        <% End If%>
                        
                            <%If intMode <> 0 And CommonFxn.User.ContactType = 0 Then%>
                            
                            <%If InStr("_01_02_", "_" & strContextType & "_") > 0 AndAlso blnIsPrivate Then%>
                                <td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">
                                Is Private
                                </td> 
                            <%End If %>

                        <td class="silver BorderLeftWhite XXSmall Bold" align="center" valign="middle">
                            Remove
                            <%If dtEnclosure.Rows.Count > 1 Then%>
                            <br />
                            <input type="checkbox" id="chkRemEnclAll" name="chkRemEnclAll" value="1" onclick="javascript:SetArrayNValueByID('chkRemEncl','chk',this.checked,'hdCheckBoxCount',true);" />
                            <%End If%>
                        </td>
                        <%End If%>
                        <%
                            Dim i As Integer, strEnclTypeDescr, strEnclDtlAnchor, strValue1, strValue As String
                            Dim iColCount, iCheckbox As Integer
                            iCheckbox = 0 : iColCount = 4 + IIf(intMode <> 0 And CommonFxn.User.ContactType = 0, 1, 0)
                            strValue = ""
                            For i = 0 To dtEnclosure.Rows.Count - 1
                                strEnclDtlAnchor = "javascript:EnclDtlEdit(" & Chr(34) & dtEnclosure.Rows(i).Item("pRowID") & Chr(34) & "," & Chr(34) & dtEnclosure.Rows(i).Item("EnclType") & Chr(34) & ")"
                                Response.Write("<tr>")
								
                                '-- View Column ---------------------------------------
                                Response.Write("<td align='left' class='BorderLeft BorderBottom BorderRight' valign='top' nowrap width='1%'>")
                                Response.Write("<input type='hidden' name='hdEnclosureID_" & i & "' id='hdEnclosureID_" & i & "' value='" & Trim(dtEnclosure.Rows(i).Item("pRowID")) & "' />")
                                
                                If Trim(dtEnclosure.Rows(i).Item("ImageName")) <> "" Then
                                    If Trim(dtEnclosure.Rows(i).Item("FileIcon")) <> "" Then
                                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtEnclosure.Rows(i).Item("FileIcon"))
                                    Else
                                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                                    End If
                                    
                                    'strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/Enclousers/" & Trim(dtEnclosure.Rows(i).Item("ImageName"))
                                    
                                    ' following line is added in place of previous commented line to support alternate path of Output and community folder, 
                                    ' Added by Mohit on 24 Jun 2015 for Indian Inc
                                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                                        "DownloadFile.aspx?FileName=Output/Enclousers/" & Trim(dtEnclosure.Rows(i).Item("ImageName")) & "&PathToken=" & _
                                        Trim(dtEnclosure.Rows(i).Item("ImagePathID"))
                                    
                                    Response.Write("<img style='cursor: pointer' alt='View Attachment' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>")
                                End If
                                Response.Write("&nbsp;</td>")
                                '-------------------------------------------------
								        
                                '-- File Type--------------------------------------
                                
                                strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                                            & " " & "true" & ", " & Chr(34) & "imgFileType_" & i & "" & Chr(34) & ", " & Chr(34) & "imgFileType_" & i & "" & Chr(34) & ", ##SHOW##)"
         
                                Response.Write("<td nowrap valign=top class='BorderRight BorderBottom' " & _
                                         "onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
                                
                                If InStr("_51_41_11_", strContextType) > 0 Then 'PO, Item, POTnA Enclosures
                                    Dim capString As String = ""
                                    capString = "76~" & IIf(Trim(strContextType) = "11", "65", IIf(Trim(strContextType) = "51", "66", "67"))
                                    
                                    Response.Write("<input type='text' id='txtFileType_" & i & "' name='txtFileType_" & i & "' maxLength='100' readonly " & _
                                                   " value='" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(capString & "~" & dtEnclosure.Rows(i).Item("EnclType"))), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:75%;"& IIf(dtEnclosure.Rows(i)("IsRead"),"color:Green;font-weight:bold;","") &"' >")
                                Else
                                    Response.Write("<input type='text' id='txtFileType_" & i & "' name='txtFileType_" & i & "' maxLength='100' readonly " & _
                                      " value='" & Replace(dtEnclosure.Rows(i).Item("EnclFileType"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:75%;"& IIf(dtEnclosure.Rows(i)("IsRead"),"color:Green;font-weight:Bold;","") &"' >")
                                
                                End If
                                Response.Write("<input type='hidden' id='hdFileType_" & i & "' name='hdFileType_" & i & "' value='" & dtEnclosure.Rows(i).Item("EnclType") & "' /> ")
                                Response.Write("<input type='button' id='btnFileType_" & i & "' name='btnFileType_" & i & "' value='' style='display:none' onclick='javascript:Update_Record(" & i & ", 0)' /> ")
                                                                
                                If intMode > 0 Then
                                    Response.Write("<img id='imgFileType_" & i & "' name ='imgFileType_" & i & "' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" & Chr(34) & "javaScript:OpenEnclosureHelp(" & i & ",'" & strContextType & "')" & Chr(34) & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                                End If
                                
                                Response.Write("</td>")
								
                                '-- Title Column ---------------------------------------
                                Response.Write("<td valign=top class='BorderRight BorderBottom'>")
                                Response.Write("<input id='txtTitle_" & i & "' name='txtTitle_" & i & "' type='text' maxLength='200' " & _
                                                " value='" & Replace(dtEnclosure.Rows(i).Item("Title"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & "" & _
                                                " class='InputNoBorder questext2' style='width:99%' onchange='javascript:Update_Record(" & i & ", 1)' >")
                                Response.Write("</td>")
								        
                                '-- numVal --------------------------------------------
                                If InStr("__11__71__", "__" & Trim(strContextType) & "__") > 0 Then
                                    Response.Write("<td nowrap valign=top align=center class='BorderRight BorderBottom'>")
                                    Response.Write("<input type='hidden' id='hdApplicable_" & i & "' name='hdApplicable_" & i & "' value='" & Val(dtEnclosure.Rows(i).Item("numVal1")) & "' /> ")
                                    Response.Write("<img id='imgApplicable_" & i & "' name ='imgApplicable_" & i & "' style='cursor: pointer;' " & _
                                                    " onclick=" & Chr(34) & "javaScript:Update_Record(" & i & ", 2)" & Chr(34) & " " & _
                                                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/" & IIf(Val(dtEnclosure.Rows(i).Item("numVal1")) > 0, "checked", "unchecked") & ".jpg' />")
                                End If
                                '--- Remove CheckBox -------------------------
                                If intMode <> 0 And CommonFxn.User.ContactType = 0 Then
                                    
                                    If InStr("_01_02_", "_" & strContextType & "_") > 0 AndAlso blnIsPrivate Then
                                        Response.Write("<td valign=top align=center class='BorderRight BorderBottom'>")
                                        Response.Write("<input type='checkbox' name='chkIsPrivate_" & i & "' id='chkIsPrivate_" & i & "' " & IIf(dtEnclosure.Rows(i).Item("IsPrivate") = 0, "", "Checked") & " value='" & dtEnclosure.Rows(i).Item("pRowId") & "'>")
                                        Response.Write("</td>")
                                    End If
                                    
                                    Response.Write("<td valign=top align=center class='BorderRight BorderBottom'>")
                                    Response.Write("<input type='checkbox' name='chkRemEncl_" & i & "' id='chkRemEncl_" & i & "' " & IIf(dtEnclosure.Rows(i).Item("RemoveFlag") = 0, "", "Checked") & " value='" & dtEnclosure.Rows(i).Item("pRowId") & "'>")
                                    Response.Write("</td>")
                                    iCheckbox += 1
                                    End If
                                    Response.Write("</tr>")
                                    strEnclTypeDescr = dtEnclosure.Rows(i).Item("EnclType")
                            Next
                        %>
                    </tr>
                </table>
                <table style='width: 100%'>
                    <tr>
                        <td style='width: 60%'>
                            <%
                                If intMode <> 0 Then
                                    Response.Write("<input id='btnAddEncl' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' type='button' value='Upload...' onclick='javascript:EnclouserDtlAdd(30)' name='btnAddEncl' />&nbsp;")
                                End If
                                Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
                            %>
                        </td>
                        <td align='right' style='width: 40%'>
                            <%
                                If intMode <> 0 AndAlso CommonFxn.User.ContactType = 0 Then
                                    If InStr("_01_02_", "_" & strContextType & "_") > 0 AndAlso blnIsPrivate Then
                                        Response.Write("&nbsp;<input type='button'  name='btnSave1' id='btnSave1' value='Save' class='InputButtonBorder XXSmall' onclick='javascript:BulkActionSave()' style='width: 60px; height: 20px' />&nbsp;")
                                    End If
                                    If intParentID = 0 And dtEnclosure.Rows.Count > 0 Then
                                        Response.Write("&nbsp;<input type='button'  name='btnRemove' id='btnRemove' value='Remove' class='InputButtonBorder XXSmall' onclick='javascript:BulkAction(7, " & Chr(34) & "Remove" & Chr(34) & ")' style='width: 60px; height: 20px' />&nbsp;")
                                    End If
                                End If
                            %>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
    </table>
    <input type="submit" name="btnRefresh" id="btnRefresh" value="Refresh" style="width: 0px;
        height: 0px; visibility: hidden;" />
    <input type="button" name="btnSave" id="btnSave" value="Save" runat="server"
        style="width: 0px; height: 0px; visibility: hidden;" />
    <input type="button" name="btnUpdate" id="btnUpdate" value="Update" runat="server"
        style="width: 0px; height: 0px; visibility: hidden;" />
    <input type="hidden" name="hdPageNo" id="hdPageNo" />
    <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
    <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
    <!-- ------------- C1 Window--------------------------------------------------- -->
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
