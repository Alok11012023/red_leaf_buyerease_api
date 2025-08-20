<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.MaterialNavDtl"
    CodeFile="MaterialNavDtl.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrClaim" runat="server">
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style='margin: 0 0 0 0'>
    <div runat="server">
        <script type="text/javascript" language="javascript">

        function selectme(jItemDs, jItemID, jCatgID)
		{
			var jReturnDescr='', jReturnID='', jReturnMode=<%=FieldReturnVal%>;
			jReturnDescr = strTrans(strTrans(strTrans(jItemDs, "<%=Chr(253)%>", "'" ), "<%=Chr(254)%>", " " ), "<%=Chr(252)%>", '<%=Chr(34)%>' );
			jReturnID = strTrans(strTrans(strTrans(jItemID, "<%=Chr(253)%>", "'"), "<%=Chr(254)%>", " "), "<%=Chr(252)%>", '<%=Chr(34)%>' )
				+"|"+ strTrans(strTrans(strTrans(jCatgID, "<%=Chr(253)%>", "'" ), "<%=Chr(254)%>", " " ), "<%=Chr(252)%>", '<%=Chr(34)%>' ) 

			<%
			    If Trim(HelpIdfield) <> "" Then
				    Response.Write("if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1." & HelpIdField & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & " != null) { " & vbnewline)
				    Response.Write("window.opener.document.Form1." & HelpIdfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value = allTrim(jReturnID);" & vbnewline)
				    if Trim(HelpTextfield) <> "" Then
					    Response.Write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value = allTrim(jReturnDescr);" & vbnewline)
					    Response.Write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".focus();" & vbnewline)
				    Else
					    Response.Write("window.opener.document.Form1." & HelpIdfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".focus();" & vbnewline)
				    End If
				    Response.Write("}" & vbnewline)
				End If
				If intNAVMode = 6 Then
				    Response.Write("window.close();" & vbnewline)
				End If
			%>
		}

//		function OpenForm(jRowID)
//			{
//           		OpenFormParamEx(jRootPath + "/" + "Master/MaterialMaster/MaterialEntry.aspx", "OptionID=<%=strOptionID%>&ItemTypeID=<%=cboItemType.SelectedValue%>&CatgID=<%= cboItemCategory.SelectedValue%>&intmode=2&pRowID="+jRowID+"", "_blank", '', '');
//			}

//	    function OpenStyleEntry(jMode, pRowID)
//		    {
//                //window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/MaterialMaster/MaterialEntry.aspx?OptionID=<%=strOptionID%>&ItemTypeID=<%=cboItemType.SelectedValue%>&CatgID=<%= cboItemCategory.SelectedValue%>&intmode=1&pRowID="+pRowID+"","_blank","");
//                OpenFormParamEx(jRootPath + "/" + "Master/MaterialMaster/MaterialEntry.aspx", "OptionID=<%=strOptionID%>&ItemTypeID=<%=cboItemType.SelectedValue%>&CatgID=<%= cboItemCategory.SelectedValue%>&intmode=1&pRowID="+pRowID+"", "_blank", '', '');
//		    }
//         function EditCatg(pGenID)
//			{
//            	//window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenDetail.aspx"%>?GenID='+140+"&MainID=&pRowID=<%=cboItemCategory.SelectedValue%>&Mode=2&OptionID=301085000","listMaterial","toolbars=no, scrollbars, status=no, width=560, height=400");
//                OpenFormParamEx(jRootPath + "/" + "Master/General/GenDetail.aspx","GenID="+140+"&MainID=&pRowID=<%=cboItemCategory.SelectedValue%>&Mode=2&OptionID=301085000", "listMaterial","toolbars=no, scrollbars, status=no, width=560, height=400", '');
//                jsCallMasterForm('GEN_ENTRY', '140', '', '301085000', <%=cboItemCategory.SelectedValue%>)
//				return;
//			}	
//            
            function ShowReport()	
		    {
		        var jCriteria = '';
		        <%
		            If cboItemCategory.Items.Count > 0 Then
		                Response.Write("jCriteria = '" & FrontObject.FixURL(cboItemCategory.SelectedValue & "|" & cboItemCategory.SelectedItem.Text & " - " & cboItemType.SelectedItem.Text, False) & "';" & vbNewLine)
		            End If
		        %>
                //window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtTohtml.aspx?ParamInfo=110&OptionID=<%=strOptionID%>&setDefValue=&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=" + jCriteria);
                OpenFormParamEx(jRootPath + "/" + "Reports/DtToHtml.aspx", "ParamInfo=110&OptionID=<%=strOptionID%>&setDefValue=&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=" + jCriteria, "_blank", '', '');
		    }		

        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="smCategory" runat="server">
    </asp:ScriptManager>
    <table cellspacing="0" cellpadding="1" width="100%" border="0">
        <tr class="GroupHead" height="24">
            <td colspan="7" class="GroupHead">
                <%=strItemDescr%>
                Master
            </td>
            <td align="right">
                &nbsp;
                <%If intOpenMode <> 1 Then%>
                <input id="btnbck" class="InputTopButton" style="width: 46px; height: 22px" onclick="javascript:CloseME()"
                    type="button" value="Exit" name="btnbck" />
                <%End If%>
                &nbsp;
            </td>
        </tr>
        <tr height="24">
            <td align="left" valign="middle" width="1%">
                &nbsp;Material&nbsp;
            </td>
            <td align="left" valign="middle" colspan='3'>
                <asp:DropDownList ID="cboItemType" runat="server" CssClass="questext2" Height="22"
                    Width="185px" AutoPostBack="True">
                </asp:DropDownList>
                &nbsp;
            </td>
            <td align="left" valign="middle" width="1%">
                <%="&nbsp;<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "140" & Chr(34) & "," & Chr(34) & cboItemType.SelectedValue & Chr(34) & ")'>Category</a>&nbsp;"%>
            </td>
            <td align="left" valign="middle" nowrap colspan='3'>
                <asp:DropDownList ID="cboItemCategory" runat="server" Height="22" CssClass="questext2"
                    Width="160px" AutoPostBack="True">
                </asp:DropDownList>
                <%= "&nbsp;" & IIf(cboItemCategory.Items.Count > 0, "<img " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Add New Category") & " style='cursor:pointer' src='../../sysImages/file.gif' onclick='javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & "," & Chr(34) & "140" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "301085000" & Chr(34) & "," & Chr(34) & cboItemType.SelectedValue & Chr(34) & ")'>", "")%>
                <%--<%= "&nbsp;" & IIf(cboItemCategory.Items.Count > 0, "<img style='cursor:pointer' src='../../sysImages/file.gif' onclick='javascript:EditCatg(" & Chr(34) & "140" & Chr(34) & ")'>", "")%>--%>
            </td>
        </tr>
        <tr height="24">
            <td>
                &nbsp;Search
            </td>
            <td colspan='3'>
                <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
                <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="Go" name="btnSearchGo" runat="server" />
            </td>
            <td nowrap colspan='3'>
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
                    style='width: 0px; height: 0px; visibility: hidden' />
                <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value=''
                    style='width: 0px; height: 0px; visibility: hidden' />
                &nbsp;
            </td>
            <td align='right'>
                &nbsp;
                <%
                    'OpenFormParamEx(jRootPath + "/" + "Master/MaterialMaster/MaterialEntry.aspx", "OptionID=301068000&ItemTypeID=02&CatgID=DEL0001484&intmode=1&pRowID="& Chr(34) & Chr(34) &"", "_blank", '', '');
                    If cboItemType.Items.Count > 0 And cboItemCategory.Items.Count > 0 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001", cboItemType.SelectedValue) Then
                        strAnchorStringDtl = "onclick='OpenFormParamEx(" & Chr(34) & "MaterialEntry.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & "&ItemTypeID=" & cboItemType.SelectedValue & "&CatgID=" & cboItemCategory.SelectedValue & "&intmode=1&pRowID=" & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ");'"
                        Response.Write("<input type='button' id='btnStyle' name='btnStyle' value='Add' " & strAnchorStringDtl & " class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' tabindex='44' />")
						        
                        'Response.Write("<input type='button' id='btnStyle' name='btnStyle' value='Add' onclick='OpenStyleEntry(1," & Chr(34) & Chr(34) & ")' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' tabindex='44' />")
                    End If
						    
                    If intNAVMode = 0 And cboItemType.Items.Count > 0 And cboItemCategory.Items.Count > 0 And DtMaterial.Rows.Count > 0 Then
                        strAnchorStringDtl = "jsOpenReport(" & Chr(34) & "110" & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ",1,0,0,0, " _
                                                 & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," _
                               & Chr(34) & Chr(34) & "," & Chr(34) & FrontObject.FixURL(cboItemCategory.SelectedValue & "|" & cboItemCategory.SelectedItem.Text & " - " & cboItemType.SelectedItem.Text, False) & Chr(34) & ")"
						        
                        Response.Write("<input type='button' id='btnListing' name='btnListing' value='Listing' onclick='javascript:" & strAnchorStringDtl & "' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-right:4px; margin-left:4px;' TabIndex='98' />")
                        ''Response.Write("<input type='button' id='btnListing' name='btnListing' value='Listing' onclick='javascript:ShowReport()' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-right:4px; margin-left:4px;' TabIndex='98' />")
                    End If
                %>
            </td>
        </tr>
    </table>
    <%
        FillGrid()
    %>
    <%--<table cellspacing="0" cellpadding="1" width="100%" border="0">
		        <tr>
				    <td colspan="12" align="right" valign="top" class='BorderTopSilver'>&nbsp;
					    <input id='ButtEnable' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' value='Enable' name='ButtEnable' runat='server' />
					    <input id='ButtDisable' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' value='Disable' name='ButtDisable' runat='server' />
					    <input id='ButtRemove' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' value='Remove' name='ButtRemove' runat='server' />
				    </td>
			    </tr>
			</table>--%>
    <input type="hidden" id="hdDtlID" name="hdDtlID" />
    <input type="text" name="hdDtl" id="hdDtl" style="width: 0px; height: 0px" onfocus="ShowItem()" />
    <input type="hidden" id="hdMatID" name="hdMatID" />
    <input type="hidden" id="hdCatgID" name="hdMatID" />
    <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
    <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
    <%
        Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
        Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
    %>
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
