<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.HelpForm" CodeFile="helpform.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head id="Head1" runat="server" >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
	    <link id="cssLink" runat ="server"  rel="stylesheet" type="text/css" />
	</head>

	<body onload="pload()" style="margin: 0 0 0 0">
     <div id="Div1" runat = "server">
	    <script type="text/javascript" language="javascript">

        function SelectCheckBoxes()
            {
            var i, sSelectedIDs='', sSelectedDs='', sSep=')S(';
            if (document.Form1.chkHelpSelect == null) return false;
            
            // --------- Check if any Selected -------------------------------
            if(!CheckIfSelected(document.Form1.chkHelpSelect)) {
                    alert("Select at least one record");
                    return;
                }
            // ---------------------------------------------------------------

            // --------- Build String ----------------------------------------
			if (document.Form1.chkHelpSelect.length == null)
			        {
				        if (document.Form1.chkHelpSelect.checked) {
                                sSelectedIDs += document.Form1.hdHelpSelectID.value;
                                sSelectedDs += document.Form1.hdHelpSelectDescr.value;
				            }
				    }
				else
				    {
			            for (i=0;i<document.Form1.chkHelpSelect.length;i++)
				            if (document.Form1.chkHelpSelect[i].checked) {
                                    sSelectedIDs += (IsBlank(sSelectedIDs) ? "" : sSep) + document.Form1.hdHelpSelectID[i].value;
                                    sSelectedDs += (IsBlank(sSelectedDs) ? "" : sSep) + document.Form1.hdHelpSelectDescr[i].value;
				                }
				     }
            // ---------------------------------------------------------------

            // --------- Return Values ---------------------------------------
			if(parent.window.opener == null)
			    {
			        window.returnValue=sSelectedIDs;
			        window.close();
			        return;
			    }
			
        <%
            If(FieldIndex < 0) Then
                If(ReturnText="T") Then Response.Write(" SetParentValueByID('" & HelpTextfield &"', '', sSelectedDs);" & vbNewLine)
                Response.Write("  SetParentValueByID('" & HelpIdfield &"', '', sSelectedIDs);" & vbNewLine)
                
                 If Trim(HelpButtonOnSelction) <> "" Then
                    Response.Write("  obj = GetParentObjectByID('" & Trim(HelpButtonOnSelction) & "');" & vbNewLine)
                    Response.Write("  if(obj != null) obj.click();" & vbNewLine)
                    Response.Write("  if (" & myparam.item("SelectionType") & " == 1) window.close();" & vbNewLine)
                    Response.Write("  return;" & vbNewLine)
                End If
                
                If(val(myparam.item("SelectionType"))=1) Then
                    Response.Write("  var obj = GetParentObjectByID('" & HelpTextfield & "'); " & vbNewLine)
                    Response.Write("  if(obj != null) obj.focus();  " & vbNewLine)
                    Response.Write("  window.close(); " & vbNewLine)
                Else If(val(myparam.item("SelectionType"))=2) Then
                    Response.Write("  var obj = GetParentObjectByID('Form1'); " & vbNewLine)
                    Response.Write("  if(obj != null) obj.submit(); " & vbNewLine)
                    Response.Write(" window.close();")
                End If 
            Else
                Response.Write(" var objText, objID, objForm; " & vbNewLine)
                Response.Write(" objText = GetParentObj('" & HelpTextfield & "', "& FieldIndex &"); " & vbNewLine)
                Response.Write(" objID = GetParentObj('" & HelpIdfield & "', "& FieldIndex &"); " & vbNewLine)
                Response.Write(" objForm = GetParentObjectByID('Form1'); //GetParentObj('Form1'); " & vbNewLine)
                If(ReturnText="T") Then Response.Write(" if(objText!=null) objText.value = sSelectedDs;" & vbNewLine)
                Response.Write(" if(objID!=null) objID.value = sSelectedIDs;" & vbNewLine)
                
                If(val(myparam.item("SelectionType"))=1) Then
                    Response.Write("  if(objText!=null) objText.focus();" & vbNewLine)
                    Response.Write("  window.close(); " & vbNewLine)
                Else If(val(myparam.item("SelectionType"))=2)  Then
                    Response.Write("  if(objForm!=null) objForm.submit(); " & vbNewLine)
                    Response.Write(" window.close();")
                End If 
            End If


          %>

            // ---------------------------------------------------------------
        }

    function selectmebyId(sSelectedDs, sSelectedID)
	    {
		    var obj;
			sSelectedDs = strTrans(sSelectedDs,"_"," ");
			sSelectedID = strTrans(sSelectedID,"_"," ");		
            <%
                If(FieldIndex>-1) Then Response.Write(" selectme(sSelectedDs, sSelectedID); return;" & vbNewLine)

                If Trim(HelpAddONReturnValue) <> "" Then Response.Write(" sSelectedID = '" & HelpAddONReturnValue & "|' + sSelectedID;" & vbNewLine)
                If ReturnText="T" Then
                    Response.Write(" SetParentValueByID('" & HelpTextfield & "', '', sSelectedDs);" & vbNewLine)
                End If
                Response.Write(" SetParentValueByID('" & HelpIdfield & "', '', sSelectedID);" & vbNewLine)
 
                If Trim(HelpButtonOnSelction) <> "" Then
                    Response.Write("  obj = GetParentObjectByID('" & Trim(HelpButtonOnSelction) & "');" & vbNewLine)
                    Response.Write("  if(obj != null) obj.click();" & vbNewLine)
                    Response.Write("  if (" & myparam.item("SelectionType") & " == 1) window.close();" & vbNewLine)
                    Response.Write("  return;" & vbNewLine)
                End If

                If (Val(MyParam.Item("SelectionType")) = 1) Then
                    Response.Write("  obj = GetParentObjectByID('" & HelpTextfield & "'); " & vbNewLine)
                    If (Val(MyParam.Item("ForceOnChange")) = 1) Then
                        Response.Write("    if(obj!=null) obj.onchange();" & vbNewLine)
                    Else
                        Response.Write("    if(obj!=null) obj.focus();" & vbNewLine)
                    End If
                    Response.Write("  window.close();" & vbNewLine)
                ElseIf (Val(MyParam.Item("SelectionType")) = 2) Then
                    Response.Write("  obj = GetParentObjectByID('Form1'); " & vbNewLine)
                    Response.Write("  if(obj != null) obj.submit(); " & vbNewLine)
                    Response.Write("  window.close();" & vbNewLine)
                ElseIf (Val(MyParam.Item("SelectionType")) > 5) Then
                    Response.Write("  SetParentValueByID('" & iif(HelpIdfield="","hdID2",HelpIdfield) & "', '', sSelectedID); " & vbNewLine)
                    Response.Write("  obj = GetParentObjectByID('" & iif(HelpTextfield="","hdID",HelpTextfield) & "'); " & vbNewLine)
                    Response.Write("  if(obj != null){  " & vbNewLine)
                    Response.Write("      obj.value = sSelectedDs; " & vbNewLine)
                    Response.Write("      obj.focus();  " & vbNewLine)
                    Response.Write("  }" & vbNewLine)
                    Response.Write("  window.focus(); " & vbNewLine)
                End If
            %>
	    }


    function selectme(sSelectedDs, sSelectedID)
	    {
		    var obj, objText, objID, objForm, sObj;
			sSelectedDs = strTrans(sSelectedDs,"_"," ");
			sSelectedID = strTrans(sSelectedID,"_"," ");		

            <%
                Response.Write(" sObj = '"& HelpTextfield &"';  " & vbNewLine)
                If(FieldIndex < 0) Then 
                    Response.Write(" if(sObj.indexOf('[') < 0) { " & vbNewLine)
                    Response.Write("    selectmebyId(sSelectedDs, sSelectedID); return; }" & vbNewLine)
                End  If

                If Trim(HelpAddONReturnValue) <> "" Then Response.Write(" sSelectedID = '" & HelpAddONReturnValue & "|' + sSelectedID;" & vbNewLine)

                Response.Write(" objText = GetParentObj('" & HelpTextfield & "', "& FieldIndex &"); " & vbNewLine)
                Response.Write(" objID = GetParentObj('" & HelpIdfield & "', "& FieldIndex &"); " & vbNewLine)
                Response.Write(" objForm = GetParentObjectByID('Form1'); //GetParentObj('Form1'); " & vbNewLine)

                If ReturnText="T" Then Response.Write(" if(objText!=null) objText.value = sSelectedDs;" & vbNewLine)
                Response.Write(" if(objID!=null) objID.value = sSelectedID;" & vbNewLine)
 
                If Trim(HelpButtonOnSelction) <> "" Then
                    Response.Write("    var obj = GetParentObjectByID('" & Trim(HelpButtonOnSelction) & "');" & vbNewLine)
                    Response.Write("    if(obj != null) obj.click();" & vbNewLine)
                    Response.Write("    if (" & myparam.item("SelectionType") & " == 1) window.close();" & vbNewLine)
                    Response.Write("    return;" & vbNewLine)
                End If

                If (Val(MyParam.Item("SelectionType")) = 1) Then
                    If (Val(MyParam.Item("ForceOnChange")) = 1) Then
                        Response.Write("    if(objText!=null) objText.onchange();" & vbNewLine)
                    Else
                        Response.Write("    if(objText!=null) objText.focus();" & vbNewLine)
                    End If                    
                    Response.Write("    window.close();" & vbNewLine)
                ElseIf (Val(MyParam.Item("SelectionType")) = 2) Then
                    Response.Write("    if(objForm!=null) objForm.submit();" & vbNewLine)
                    Response.Write("    window.close();" & vbNewLine)
                ElseIf (Val(MyParam.Item("SelectionType")) > 5) Then
                    Response.Write("    objText = GetParentObj('" & iif(HelpTextfield="","hdID",HelpTextfield) & "', "& FieldIndex &"); " & vbNewLine)
                    Response.Write("    objID = GetParentObj('" & iif(HelpIdfield="","hdID2",HelpIdfield) & "', "& FieldIndex &"); " & vbNewLine)
                    Response.Write("    if(objText!=null) objText.value=sSelectedDs; " & vbNewLine)
                    Response.Write("    if(objID!=null) objID.value=sSelectedID;" & vbNewLine)
                    Response.Write("    if(objText!=null) objText.focus();" & vbNewLine)
                    Response.Write("    window.focus();" & vbNewLine)               
                End If
            %>
	}

    function closeme()
	    {	
		    <%
                If(val(myparam.item("SelectionType")) = 6) Then
                    If(FieldIndex<0) Then
                        Response.Write("  SetParentValueByID('" & HelpIdfield & "', '', '');" & vbNewLine)
                    Else
                        Response.Write(" var obj = GetParentObj('" & HelpIdfield & "', "& FieldIndex &"); " & vbNewLine)
                        Response.Write(" if(obj!=null) obj.value = ''; " & vbNewLine)
                    End If
                    Response.Write("  window.close();" & vbNewLine)
                Else If(val(myparam.item("SelectionType"))=7)  Then
                    Response.Write(" var obj = GetParentObjectByID('Form1'); " & vbNewLine)
                    Response.Write(" if(obj != null) obj.submit(); " & vbNewLine)
                    Response.Write("  window.close();")
                End If 
            %>
	    }

    function FabricEntry(intNo)
	    {
		    if(intNo == 1)
			    {
			    if(<%=intFabType%>==1)
				    window.open("../Masters/Fabric/FabricEntryBO.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strFabID%>&FabType=1#Color")
			    else if(<%=intFabType%>==2)
				    window.open("../Masters/Fabric/FabricEntryWvn.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strFabID%>&FabType=2#Color")
			    else
				    window.open("../Masters/Fabric/FabricEntryPrd.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strFabID%>&FabType=3#Color")
			    }
		    else if(intNo == 2)
			    {
				    if(<%=intFabType%>==2)
					    window.open("../Masters/Fabric/ColorMatrixWvn.aspx?Fabid=<%=strFabID%>")
				    else if(<%=intFabType%>==3)
					    window.open("../Masters/Fabric/FabColorMatrix.aspx?RowID=<%=strFabID%>&ItemType=02")
    //					window.open("FabricEntryPrd.aspx?pRowID=<%=strFabID%>&FabType=3#Color")	
			    }
	    }
	
    function Select()
	    {
		    var str='';
		    var strDescr='';
		
		    for(i=0;i<<%=HelpTable.rows.count%>;i++)
			    {
			       if (document.Form1.Chk[i].checked)
					    {
						    str = str + ((str=='') ? '':',') +"'"+ document.Form1.Chk[i].value +"'";
						    strDescr = strDescr + ((strDescr=='') ? '':',') + document.Form1.hdColDescr[i].value ;
					    }
			    }
		    selectme(strDescr,str)
	    }
		</script>
	 </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="smRuleList" runat= "server"></asp:ScriptManager>

			<% 
			    Response.Write("<table width='100%' border='0' cellpadding='2' cellspacing='0'>")
			    Dim i, j, intRow, intIncr, ColCount As Integer, Cols() As String

			    Cols = Split(MyParam.Item("ShowColumn"), ",")
			    ColCount = Cols.Length + 2

			    Response.Write("<tr class='GroupHead' height='22'>")
			    Response.Write("<td colspan='4'>" & MyParam.Item("Caption") & "</td>")
			    Response.Write("<td>")
			    If intHelpType = 1 Then
			        Response.Write("<input type='submit' class='inputTopButton' value='Select' onclick='Select()'>")
			    End If
			    If MyParam.Item("SelectionType") > 5 Then
			        Response.Write("<input type=button class='InputTopButton' value='Exit' onclick='closeme()'>")
			    End If
			    Response.Write("&nbsp;</td>")
			    Response.Write("</tr>")
			    
			    Response.Write("<tr>")
			    If ShowSearch <> "" Then
			        Response.Write("<td width='1%'>&nbsp;Search&nbsp;</td>")
			        Response.Write("<td colspan='2'>")
						%>
							<input id="txtSearch" name="txtSearch"  style="WIDTH: 170px; HEIGHT: 22px" type="text" size="11" runat="server" />
							<input id="btnSearchGo" name="btnSearchGo" class='InputButtonBorder XXSmall' style="WIDTH: 24px; HEIGHT: 20px" type="button" value="Go" runat="server" />	                            
						<%
						    Response.Write("</td>")

						    Response.Write("<td align='right'>&nbsp;")
						    If ShowCheckbox Then Response.Write("<input type='button' id='btnSelectCheckbox' name='btnSelectCheckbox' value='Select' onclick='SelectCheckBoxes()' class='inputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />")
						    Response.Write("</td>")
						End If
						
						Response.Write("<td align='right' colspan='" & IIf(ShowSearch <> "", "1", "5") & "'>&nbsp;")
						Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ") '>")
						Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
						If intTotalPages > 1 And intSelectedPage > 0 Then
						    Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
						End If
						If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
						    Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
						End If
						    
						Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
						Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						%>
                            <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='' style='width: 0px;height: 0px; visibility:hidden' />
                        <%
                            Response.Write("</td>")
                            Response.Write("</tr>")
                            Response.Write("</table>")
						
                            Response.Write("<table width='100%' border='0' cellpadding='2' cellspacing='0'>")
                            Response.Write("<tr>")
                            If ShowCheckbox Then
                                Response.Write("<th nowrap width='1%' align='center'>")
                                Response.Write("<input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkHelpSelect, this.checked)'></th>")
                            End If
                            For j = 0 To Cols.Length - 1
                                Response.Write("<th nowrap align=Left " & IIf(ColCount = 3, IIf(intHelpType = 1, "colspan=7", "colspan=4"), "class='BorderLeftWhite'") & ">" & Replace(SetCaption(Cols(j)), "_", " ") & "&nbsp;</th>")
                            Next
                            Response.Write("</tr>")

						' Put Data
						intRow = (intSelectedPage * intPageSize)
						
						For i = intRow To HelpTable.Rows.Count - 1
						    Response.Write("<tr>")
						    For j = 0 To Cols.Length - 1
						        If ShowCheckbox Then
						            Response.Write("<td nowrap width='1%' align='center' class='BorderLeft BorderBottom'>")
						            Response.Write("<input type='checkbox' id='chkHelpSelect' name='chkHelpSelect' value='1' />")
						            Response.Write("<input type='hidden' id='hdHelpSelectID' name='hdHelpSelectID' value='" & Replace(Trim(HelpTable.Rows(i).Item("ReturnValues")), "'", "&#39;") & "' />")
						            Response.Write("<input type='hidden' id='hdHelpSelectDescr' name='hdHelpSelectDescr' value='" & Replace(Trim(HelpTable.Rows(i).Item(Trim(Cols(0)))), "'", "&#39;") & "' />")
						        End If
						        If UCase(Trim(Cols(j))) = UCase(Trim(MyParam.Item("Linkon"))) Then
						            Response.Write("<td nowrap " & IIf(ColCount = 3, "colspan=4", "") & IIf(j = 0, " class='BorderLeft BorderRight BorderBottom'", "class='BorderRight BorderBottom'") & ">")
						            'Response.Write("<a class='AncHomePage' href=javascript:selectme('" & Replace(Replace(Replace(Replace(HelpTable.Rows(i).Item(Trim(Cols(j))), " ", "_"), "'", "\'"), Chr(9), ""), Chr(13), "") & "','" & Trim(Replace(Replace(Replace(HelpTable.Rows(i).Item("ReturnValues"), " ", "_"), "'", "\'"), "/", "//")) & "')>" & HelpTable.Rows(i).Item(Trim(Cols(j))) & "</a>")
						            Response.Write("<a class='AncHomePage' href=javascript:selectme('" & Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(HelpTable.Rows(i).Item(Trim(Cols(j))), " ", "_"),"\","\\"), "'", "\'"), Chr(9), ""), Chr(10), ""), Chr(13), ""), "<", "&lt;"), ">", "&gt;"), Chr(34), "\" & Chr(34)) & "','" & Trim(Replace(Replace(Replace(HelpTable.Rows(i).Item("ReturnValues"), " ", "_"), "'", "\'"), "/", "//")) & "')>" & HelpTable.Rows(i).Item(Trim(Cols(j))) & "</a>")
						            Response.Write("</td>")
						        Else
						            Response.Write("<td class='BorderLeft BorderRight BorderBottom' nowrap>" & HelpTable.Rows(i).Item(Trim(Cols(j))) & "&nbsp;</td>")
						        End If
						        If intHelpType = 1 Then
						            Response.Write("<td nowrap " & IIf(j = 0, "colspan=3 class='BorderLeft BorderRight BorderBottom'", "class='BorderRight BorderBottom'") & ">")
						            Response.Write("<input type='checkbox' id='Chk' name='Chk' value='" & HelpTable.Rows(i).Item("returnValues") & "' " & IIf(InStr(strMoreCriteria, HelpTable.Rows(i).Item("returnValues")) > 0, " checked=true ", "") & ">")
						            Response.Write("<input type='hidden' id='hdColDescr' name='hdColDescr' value='" & Replace(Replace(Replace(Replace(HelpTable.Rows(i).Item(MyParam.Item("Linkon")), " ", "_"), "'", "\'"), Chr(9), ""), Chr(13), "") & "'>")
						            Response.Write("</td>")
						        End If
						    Next
						    Response.Write("</tr>")
						    intIncr = intIncr + 1
						    If intIncr = intPageSize Then Exit For
						Next
						Response.Write("<tr><td class='BorderPageBottom' colspan=" & IIf(intHelpType = 1, ColCount + 3, (ColCount)) & ">&nbsp;</td></tr>")
						Response.Write("</Table>")
				%>
	            <!-- --------------C1 Window--------------------------------------------------- -->
                <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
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
