<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.AssoRight" CodeFile="AssoRight.aspx.vb" %>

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
    <div id="Div1" runat="server">
        <script type="text/javascript" language="javascript">
//    function Detail(jAssoID, jMode) {
//			if(<%=intAssoMode%>==2)
//                OpenFormParamEx("<%=strFormName%>","GenTypeID=<%=strGenTypeID%>&OptionId=<%=strOptionID%>&AssociateTypeID=<%=cboAssoType.SelectedItem.Value%>&AssoType=<%=strAssoType%>&AssoID=" + jAssoID + "&Mode=" + jMode +"&Param=<%=intAssoMode%>|"+ GetValueByID('TxtSearch'), "_blank",'','');
//			else
//                OpenFormParamEx("AssoEntry.aspx", "GenTypeID=<%=strGenTypeID%>&OptionId=<%=strOptionID%>&AssociateTypeID=<%=cboAssoType.SelectedItem.Value%>&AssoType=<%=strAssoType%>&AssoID="+jAssoID+"&Mode=" + jMode +"&Param=<%=intAssoMode%>|" + GetValueByID('TxtSearch'), "_blank",'','');
//		}

//	function DetailAddress(jAssoID, jRowID, jType) {
//            OpenFormParamEx("AddressDetail.aspx", "GenTypeId=<%=strGenTypeID%>&OptionID=<%=strOptionID%>&AssoType=<%=cboAssoType.SelectedItem.Value%>&AssoID="+jAssoID+"&Param=&AssociateTypeID=<%=cboAssoType.SelectedItem.Value%>&AddrType="+jType+"&Mode=&pRowID="+jRowID+"&NumVal=", "_blank","toolbars=no, scrollbars, status, width=720, height=300",'');
//		}
//		
//    function DetailContact(jAssoID, jRowID, jType) {
//            OpenFormParamEx("ContactDetail.aspx", "GenTypeId=<%=strGenTypeID%>&OptionID=<%=strOptionID%>&AssoType=<%=cboAssoType.SelectedItem.Value%>&AssoID="+jAssoID+"&Param=&AssociateTypeID=<%=cboAssoType.SelectedItem.Value%>&AddrType="+jType+"&Mode=&pRowID="+jRowID+"&NumVal=", "_blank","toolbars=no, scrollbars, status =yes, width=780, height=500",'');
//	    }    

//	function ShowReport(jGenID, jType,jSelect) {
//            var sURL = '', sParam = '';
//            <%--
//                Response.Write("sParam += 'OptionID=" & Trim(strOptionID) & "&setDefValue=" & FrontObject.FixURL(Trim(strParamString)) & "" _
//                    & "&SetText=" & FrontObject.FixURL(Trim(strParamText), false) & "';" & vbNewLine)
//                        --%>

//			switch (jGenID) {
//				case 'ASSO':				// Listing & Adv Search
//                        sURL = "Helps/SelectionCriteria.aspx";
//		                sParam += "&ParamInfo=" + jGenID + jType + "&SearchID=hdParam&SearchText=hdParamText&SearchGo=" + ((jSelect == 1) ? "Buttgo" : "") + "&MoreCriteria=";
//						break;
//				case 'AADD':				// Address Listing
//                        sURL = "Helps/SelectionCriteria.aspx";
//		                sParam += "&ParamInfo="+ jGenID + jType + "&SearchID=hdParam&SearchText=hdParamText&SearchGo=&MoreCriteria=" + jType + "";
//						break;
//				case 'ACON':				// Contact Listing
//                        sURL = "Helps/SelectionCriteria.aspx";
//		                sParam += "&ParamInfo=" + jGenID + jType + "&SearchID=hdParam&SearchText=hdParamText&SearchGo=&MoreCriteria=" + jType + "";
//						break;
//				case 'CUSTDEPT':				// Customer Department
//                        sURL = "Helps/SelectionCriteria.aspx";
//		                sParam += "&ParamInfo=" + jGenID + "&SearchID=hdParam&SearchText=hdParamText&SearchGo=&MoreCriteria=";
//						break;
//				case 'STAT':				// Statistics
//                        sURL = "Reports/Statistics.aspx";
//		                sParam += "&StatisticsID=" + jType + "&LevelID=0&SearchID=hdParam&SearchText=hdParamText&SearchGo=";
//						break;
//				default:			// Listing
//						break;
//				}
//            // ------ Open Form -----------------------------------------------
//            OpenFormParamEx(jRootPath + "/" + sURL, sParam, "_blank", ((jSelect == 1) ? "toolbar=no, status=yes, scrollbars=yes" : ""), 0);
//            // ----------------------------------------------------------------
//		}
        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <table cellspacing="0" cellpadding="1" width="100%" border="0">
        <tr class="GroupHead" height="22">
            <td nowrap align="left" colspan="5">
                <%
                    Response.Write("" & cboAssoType.SelectedItem.Text & " Setup" & "<span class='XXSmall'>&nbsp;[" & dtDtl.Rows.Count & "]</span>")
                %>
            </td>
            <td nowrap align="right">
                &nbsp;
                <%If intOpenMode <> 1 Then%>
                <input name="btnbck" id="btnbck" class="InputTopButton" style="width: 46px; height: 22px" onclick="javascript:CloseME()"
                    type="button" value="Exit" />
                <%End If%>
            </td>
        </tr>
        <tr>
            <%If cboAssoType.Visible Then%>
            <td valign="middle" nowrap align="left">
                &nbsp;<%=strAssoDescr%>&nbsp;
                <asp:DropDownList ID="cboAssoType" runat="server" AutoPostBack="true" Height="22"
                    Width="160px" Font-Size="X-Small">
                </asp:DropDownList>
                &nbsp;
            </td>
            <%End If%>
            <td valign="middle" nowrap align="left" colspan="<%=Iif(cboAssoType.Visible,2,3)%>">
                &nbsp;Search
                <input name="TxtSearch" id="TxtSearch" class="InputText" style="width: 100px; height: 24px" type="text"
                    size="11" runat="server" />
                <input name="Buttgo" id="Buttgo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="Go" runat="server" />
                <%
                    strVal = "jsOpenReport(" & Chr(34) & "ASSO" + cboAssoType.SelectedItem.Value & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                     & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & "," _
                     & Chr(34) & Chr(34) & "," & Chr(34) & "hdParam" & Chr(34) & "," & Chr(34) & "hdParamText" & Chr(34) & "," _
                     & Chr(34) & IIf(cboAssoType.SelectedItem.Value = 1, "Buttgo", "") & Chr(34) & "," _
                     & Chr(34) & "" & Chr(34) & ")"
                    
                    Response.Write("<input name='ButtMore' id='ButtMore' class='InputButtonBorder XXSmall' style='width: 90px;height: 20px' type='button' value='Adv Search' onclick='javascript:" & strVal & "' />")
                %>
            </td>
            <td valign="middle" nowrap align="left" colspan="2">
                <%
                    Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' >")
                    Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                    If intTotalPages > 1 And intSelectedPage > 0 Then
                        Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ") ' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                        Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                    End If
                    Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                    Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
                %>
                <input type='submit' name='btnPageReload' id='btnPageReload' runat='server' value='Refresh' style='width: 0px; height: 0px; visibility: hidden;' />
                <input type='submit' name='btnBulkUpdate' id='btnBulkUpdate' runat='server' value='' style='width: 0px;height: 0px; visibility:hidden' />
                &nbsp;
            </td>
            <td nowrap align="right" valign="bottom" height="28">
                <%
                    Dim blnCanAdd As Boolean
                    blnCanAdd = CommonFxn.User.ContactType < 1 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001", cboAssoType.SelectedItem.Value)
                    If blnCanAdd And Val(cboAssoType.SelectedItem.Value) = 91 Then
                        If CommonFxn.ApplicationValues.Item("NoOfCompanies") <> 0 And intTotalAsso >= CommonFxn.ApplicationValues.Item("NoOfCompanies") Then blnCanAdd = False
                    End If
                    If blnCanAdd Then
                        Response.Write("<input name='btnAdd' id='btnAdd' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:Detail(" & Chr(34) & "" & Chr(34) & ",1)' type='button' value='Add' />")
                    End If
                %>
            </td>
        </tr>
    </table>
    <%
        FillGrid()
    %>

   <%-- <input type="hidden" name="hdpRowID" id="hdpRowID" />--%>
	<input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
	<input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />


    <table cellspacing="0" cellpadding="1" width="100%" border="0">
        <tr>
            <td colspan="5" align="left" valign="bottom" height="28">
                &nbsp;
                <%
                    Dim strValue As String
                    ' Associate Listing
                    If (InStr("__01__02__", cboAssoType.SelectedItem.Value) < 1) _
                            Or (cboAssoType.SelectedItem.Value = "01" And CommonFxn.GetOption("401021")) _
                            Or (cboAssoType.SelectedItem.Value = "02" And CommonFxn.GetOption("401026")) Then
                        strVal = "jsOpenReport(" & Chr(34) & "ASSO" + cboAssoType.SelectedItem.Value & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", 0, 0, 0, 0, " _
                   & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                   & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & "," _
                   & Chr(34) & Chr(34) & "," & Chr(34) & "hdParam" & Chr(34) & "," & Chr(34) & "hdParamText" & Chr(34) & "," _
                   & Chr(34) & IIf(cboAssoType.SelectedItem.Value = 1, "Buttgo", "") & Chr(34) & "," _
                   & Chr(34) & "" & Chr(34) & ")"
                        Response.Write("<a class='AncHomePage' href='javascript:" & strVal & "'>Listing</a><span class='questions'>&nbsp;|&nbsp;</span>")
                    End If

                    ' Associate Addresses
                    If (InStr("__01__02__", cboAssoType.SelectedItem.Value) < 1) _
                            Or (cboAssoType.SelectedItem.Value = "01" And CommonFxn.GetOption("401022")) _
                            Or (cboAssoType.SelectedItem.Value = "02" And CommonFxn.GetOption("401027")) Then
                        strVal = "jsOpenReport(" & Chr(34) & "AADD" + cboAssoType.SelectedItem.Value & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", 0, 0, 0, 0, " _
               & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
               & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & "," _
               & Chr(34) & Chr(34) & "," & Chr(34) & "hdParam" & Chr(34) & "," & Chr(34) & "hdParamText" & Chr(34) & "," _
               & Chr(34) & Chr(34) & "," & Chr(34) & cboAssoType.SelectedItem.Value & Chr(34) & ")"
                        Response.Write("<a class='AncHomePage' href='javascript:" & strVal & "'>Addresses</a><span class='questions'>&nbsp;|&nbsp;</span>")
                    End If

                    ' Associate Contact
                    If (InStr("__01__02__91__", cboAssoType.SelectedItem.Value) < 1) _
                            Or (cboAssoType.SelectedItem.Value = "01" And CommonFxn.GetOption("401023")) _
                            Or (cboAssoType.SelectedItem.Value = "02" And CommonFxn.GetOption("401028")) Then
                        strVal = "jsOpenReport(" & Chr(34) & "ACON" + cboAssoType.SelectedItem.Value & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", 0, 0, 0, 0, " _
              & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
              & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & "," _
              & Chr(34) & Chr(34) & "," & Chr(34) & "hdParam" & Chr(34) & "," & Chr(34) & "hdParamText" & Chr(34) & "," _
              & Chr(34) & Chr(34) & "," & Chr(34) & cboAssoType.SelectedItem.Value & Chr(34) & ")"
                        Response.Write("<a class='AncHomePage' href='javascript:" & strVal & "'>Contacts</a><span class='questions'>&nbsp;|&nbsp;</span>")
                    End If

                    ' Associate Department
                    If CommonFxn.GetOption("401024") And cboAssoType.SelectedItem.Value = "01" And CommonFxn.User.ContactType < 2 Then
                        strVal = "jsOpenReport(" & Chr(34) & "CUSTDEPT" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", 0, 0, 0, 0, " _
              & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
              & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & "," _
              & Chr(34) & Chr(34) & "," & Chr(34) & "hdParam" & Chr(34) & "," & Chr(34) & "hdParamText" & Chr(34) & "," _
              & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                        Response.Write("<a class='AncHomePage' href='javascript:" & strVal & "'>Departments</a><span class='questions'>&nbsp;|&nbsp;</span>")
                    End If
				            
                    ' Associate Statistics
                    If (InStr("__01__02__", cboAssoType.SelectedItem.Value) < 1) _
                            Or (cboAssoType.SelectedItem.Value = "01" And CommonFxn.GetOption("401086")) _
                            Or (cboAssoType.SelectedItem.Value = "02" And CommonFxn.GetOption("401087")) Then
                        strVal = "jsOpenReport(" & Chr(34) & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", 4, 0, 0, 0, " _
               & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
               & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & "," _
               & Chr(34) & Chr(34) & "," & Chr(34) & "hdParam" & Chr(34) & "," & Chr(34) & "hdParamText" & Chr(34) & "," _
               & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," _
               & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," _
               & Chr(34) & cboAssoType.SelectedItem.Value & Chr(34) & "," & Chr(34) & "0" & Chr(34) & ")"
                        strValue = IIf(cboAssoType.SelectedItem.Value = "91", "CO", IIf(cboAssoType.SelectedItem.Value = "81", "YP", IIf(cboAssoType.SelectedItem.Value = "82", "AB", IIf(cboAssoType.SelectedItem.Value = "21", "LA", IIf(cboAssoType.SelectedItem.Value = "02", "VN", "CS")))))
                        Response.Write("<a class='AncHomePage' href='javascript:" & strVal & "'>Statistics</a><span class='questions'>&nbsp;|&nbsp;</span>")
                    End If

                    ' Change View
                    If btnView.Visible Then
                        Response.Write("<a class='AncHomePage' href='javascript:SetAttributeByID(" & Chr(34) & "btnView" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "click" & Chr(34) & ", " & Chr(34) & Chr(34) & ");'>" & btnView.Value & "...</a><!--span class='questions'>&nbsp;|&nbsp;</span-->")
                    End If
                %>
            </td>
        </tr>
    </table>
    <%
        Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
        Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")

        Response.Write("<input type='hidden' id='hdMergeAssociateDescr' name='hdMergeAssociateDescr' value='' />")
        Response.Write("<input type='hidden' id='hdMergeAssociateID' name='hdMergeAssociateID' value='' />")
        Response.Write("<input type='button' id='btnMergeAssociate' name='btnMergeAssociate' value='Merge' onclick='javascript:jsMergeAssociateDataNow()' style='width:0px;height:0px;display:none' />")
    %>
    <input type='button' id='btnView' name='btnView' value='Contact View' class='InputButtonBorder XXSmall'
        style='width: 0px; height: 0px; visibility: hidden' runat="server" />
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
