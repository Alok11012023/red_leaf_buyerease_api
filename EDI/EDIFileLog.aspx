<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.EDIFileLog" CodeFile="EDIFileLog.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
        <script type="text/javascript" language="javascript">

            //----------Global Variable Intialization for C1 Wondow Object ------
            _gsC1Win = '<%=c1WinControl.ClientID%>';
            //------------------------------------------------------------------

            // ================================================================
            function CheckItemSelection(jConfirmMessage) {
                var i, chkCount = 0;
                if (document.Form1.chkRemAdd == null) return false;
                if (document.Form1.chkRemAdd.length == null) {
                    if (document.Form1.chkRemAdd.checked) chkCount += 1;
                }
                else {
                    for (i = 0; i < document.Form1.chkRemAdd.length; i++) {
                        if (document.Form1.chkRemAdd[i].checked) chkCount += 1;
                    }
                }
                if (chkCount < 1) {
                    alert('Select files first');
                    return false;
                }


                return ConfirmMessage(jConfirmMessage);
            }
            // ================================================================

            // ===== MAP File =================================================
            var ijkProcessed, ijkError, arrPOs = null;

            function MapFile(jFileRowID, jEdiType, jProfileID) {

                if (IsBlank(jFileRowID)) {
                    alert('Please specify the file to Map!');
                    return;
                }

                var strPOs = '';
                strPOs = EDIFileLog.GetListToMap(jFileRowID, jEdiType, jProfileID).value;
                if (strPOs == null || IsBlank(strPOs)) return;
                if (!confirm('Are you Sure to MAP the data imported from the file.\n\nIt might take a few minutes.')) return;
                arrPOs = strPOs.split('|');
                ijkProcessed = 0;
                ijkError = 0;

                document.all.divProcessMessage.style.display = '';

                setTimeout("MapAPO('" + jProfileID + "')", 50);

            }

            function MapAPO(jProfileID) {
                if (arrPOs == null || ijkProcessed >= arrPOs.length || IsBlank(arrPOs[ijkProcessed])) {
                    PostProcess();
                    return;
                }
                var aPOs, jRtnVal, str;
                aPOs = arrPOs[ijkProcessed].split('~');
                if (aPOs.length < 2 || IsBlank(aPOs[0]) || IsBlank(aPOs[1])) {
                    PostProcess();
                    return;
                }

                str = 'Mapping ' + (ijkProcessed + 1) + ' of ' + (arrPOs.length) + '.'
                if (ijkProcessed > ijkError) str += '<br/>' + (ijkProcessed - ijkError) + ' successfully mapped.'
                document.all.divProcessMessage.innerHTML = str;

                jRtnVal = EDIFileLog.AutoMapAPO(aPOs[0], aPOs[1], jProfileID).value;
                ijkProcessed += 1;
                if (jRtnVal == null || jRtnVal < 0) ijkError += 1;

                if (ijkProcessed < arrPOs.length) {
                    setTimeout("MapAPO('" + jProfileID + "')", 50);
                }
                else {
                    PostProcess();
                }
            }

            function PostProcess() {
                if (ijkProcessed < arrPOs.length)
                    document.all.divProcessMessage.innerHTML = document.all.divProcessMessage.innerHTML + '<br/>' + 'Mapping ABORTED.';
                else {
                    document.all.divProcessMessage.innerHTML = 'Mapping COMPLETED.';
                    SetParentWindowValueByID('hddEDIType', '', GetValueByID('hddEDIType'));
                    SetParentWindowValueByID('hddProfileID', '', GetValueByID('hddProfileID'));
                    window.opener.document.Form1.btnRefresh.click();
                }

            }

            //        function MapFile(jFileRowID)
            //            {
            //                var strMsg;
            //                if(!confirm('Are you Sure to MAP the data imported from the file.\n\nIt might take a few minutes.')) return;
            //                alert(jFileRowID);
            //                document.Form1.hdImportRowID.value = jFileRowID;
            //                strMsg = EDIFileLog.AutoMap(document.Form1.hdImportRowID.value).value;
            //                //To set Label Visibility as Hidden
            //                SetDisplayStyle(eval('document.all.divProcessMessage'),false);
            //                //---------------------------------
            //                
            //                //--------------To set ErrorMessage------------------
            //                if (!IsBlank(strMsg))
            //                    {
            //                    document.all.trMessage.innerHTML = strMsg ;
            //                    SetDisplayStyle(eval('document.all.trMessage'),true);
            //                    }
            //                //---------------------------------------------------
            //            }
            // ================================================================

            // ===== Process File =============================================
            function ProcessFile(jFileRowID) {
                if (!confirm('Are you Sure to PROCESS the data imported from the file.\n\nIt might take a few minutes.')) return;
                document.Form1.hdImportRowID.value = jFileRowID;
                document.Form1.btnProcess.click();
            }
            // ================================================================

            function ImportFile(jFileRowID) {
                document.Form1.hdImportRowID.value = jFileRowID;
                document.Form1.btnImport.click();
            }

            function UploadFile() {

                if (!IsBlank(document.Form1.inpfileup.value))
                    document.Form1.btnUpload.click();

            }

            function EDI_ViewFile(jFileName) {
                if(confirm('This shall download the file.\n\nPlease Confirm?'))
                    window.open(jFileName);
            }
            function EDI_ViewNav(sEDIFileLogID, iEDIStatus) {
                if (IsBlank(sEDIFileLogID)) return;
                var sURL = '' + jRootPath + '/EDI/EDINav.aspx?OptionID=<%=strOptionID%>&EDIType=<%=strEDIType%>&ProfileID=<%=strProfileID%>&EDIFileLogID=' + sEDIFileLogID + '&EDIStatus=' + iEDIStatus + '&ParamInfo=&OpenMode=1';
                OpenFormParamEx(sURL, '', '', '', 0);
            }
        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='4'>
                &nbsp;EDI File Log&nbsp;
            </td>
            <td nowrap align="right" colspan='2'>
                <%If intOpenMode <> 1 Then%>
                <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton"
                    style="width: 60px; height: 22px" onclick="javascript:CloseME()" />&nbsp;
                <%End If%>
                <%
                    Response.Write(" <input type='hidden' name='hddEDIType' id='hddEDIType' Value='" & strEDIType & "' />")
                    Response.Write(" <input type='hidden' name='hddProfileID' id='hddProfileID' Value='" & strProfileID & "' />")
                    %>
            </td>
        </tr>
        <tr height='24'>
            <td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderTopSilver BorderBottom BorderRight questions'>
                &nbsp;EDI Type&nbsp;
            </td>
            <td nowrap width='28%' align='left' valign='middle' class='BorderRightSilver BorderTopSilver BorderBottom questions Bold'>
                &nbsp;<%=Trim(strEDITypeDs)%>&nbsp;
            </td>
            <td nowrap width='2%' align='left' valign='middle' class='BorderRight BorderTopSilver BorderBottom questions'>
                &nbsp;Profile&nbsp;
            </td>
            <td nowrap width='48%' align='left' valign='middle' class='BorderRightSilver BorderTopSilver BorderBottom questions Bold'>
                &nbsp;<%=Trim(strProfileDs)%>&nbsp;
            </td>
            <td nowrap width='20%' nowrap align='center' rowspan='2' class='BorderTopSilver BorderBottomSilver BorderRightSilver'>
                &nbsp;
                <input id="inpfileup" type="file" runat="server" name="inpfileup" class="InputButtonBorder XXSmall"
                    onchange='UploadFile()' style="width: 70px; height: 20px" />&nbsp;
            </td>
        </tr>
        <tr style="height: 24">
            <td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderRight questions'>
                &nbsp;Search&nbsp;
            </td>
            <td nowrap width='28%' align='left' valign='middle' class='BorderRightSilver BorderBottomSilver questions Bold'>
                <input id="txtSearch" class="InputText" type="text" style="width: 80px; height: 20px"
                    name="txtSearch" runat="server" />
                <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="Go" name="btnSearchGo" runat="server" />
            </td>
            <td nowrap width='2%' align='left' valign='middle' class='BorderRight BorderBottomSilver questions'>
                &nbsp;
                <%=IIf(dtDtl.Rows.Count > intPageSize, "Page", "")%>&nbsp;
            </td>
            <td nowrap width='48%' align='left' valign='middle' class='BorderRightSilver BorderBottomSilver questions'>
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
                <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh'
                    style='width: 0px; height: 0px; display: none' />
                &nbsp;
            </td>
        </tr>
    </table>
    <%
        FillGrid()
    %>
    <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
        ForeColor="Red"></asp:Label>&nbsp;
    <div id='divProcessMessage' style='display: none' class="BorderLeft BorderBottom ErrorMessage Bold">
    </div>
    <table cellspacing='0' cellpadding='1' width='100%' border='0'>
        <tr>
            <td nowrap align="left" valign='top' colspan='2'>
                &nbsp;<img alt="All Skipped" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossGrey) %>' />&nbsp;<span class='questions'>All Skipped;</span>&nbsp;
                &nbsp;<img alt="Processed & Skipped" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed) %>' />&nbsp;<span class='questions'>Processed & Skipped;</span>&nbsp;
                &nbsp;<img alt="All Processed" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) %>' />&nbsp;<span class='questions'>All Processed;</span>&nbsp;
                &nbsp;<img alt="All Pending" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) %>' />&nbsp;<span class='questions'>All Pending;</span>&nbsp;
                
            </td>
        </tr>
        <tr>
            <td nowrap align="left" valign='top'>
               <input type="submit" name="btnAutoMap" id="btnAutoMap" value="Auto Map" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" tabindex='2'  />&nbsp;
		       <input type="submit" name="btnAutoProcess" id="btnAutoProcess" value="Auto Process" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 80px; HEIGHT: 20px" tabindex='3' />&nbsp;
               &nbsp;
            </td>
            <td align='right' valign='top'>
              <input type='submit' name='btnSkip' id='btnSkip' runat='server' value='Skip' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' />
              <input type='submit' name='btnRemove' id='btnRemove' runat='server' value='Remove'  class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' />
               &nbsp;
            </td>
        </tr>
    </table>
    <input id='btnProcess' style='width: 0px; height: 0px; visibility: hidden' type='submit' value='Process' name='btnProcess' runat='server' />
    <input id='btnImport' style='width: 0px; height: 0px; visibility: hidden' type='submit' value='Import' name='btnImport' runat='server' />
    <input id='btnUpload' style='width: 0px; height: 0px; visibility: hidden' type='submit' value='Upload' name='btnUpload' runat='server' />
    <input type="hidden" name="hdImportRowID" id="hdImportRowID" />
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
