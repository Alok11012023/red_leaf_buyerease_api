<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ItemMasterNAV" CodeFile="CatalogItemNAV.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCatalogItemNAV" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-left:0; margin-right:0; margin-top:0; margin-bottom:0">
    <div runat="server">
    <script type="text/javascript" language="javascript">  
           
     
	function CheckItemSelection(jConfirmMessage)
		{
		    var i, chkCount=0;
		    if (document.Form1.chkRemAdd == null) return false;
			if (document.Form1.chkRemAdd.length == null)
				    {
					    if (document.Form1.chkRemAdd.checked) chkCount += 1;
				    }
				else
				    {
			            for (i=0;i<document.Form1.chkRemAdd.length;i++)
				            {				
					            if (document.Form1.chkRemAdd[i].checked) chkCount += 1;
				            }	
				    }
	        if(chkCount < 1) 
	            {
	                alert('Select Items first');
	                return false;
	            }
			return ConfirmMessage(jConfirmMessage);
		}			

        // ---- Add an Item - Select Product -------------------------------------------------------
		function CallProdHelp()    
		    {
		        window.open("../../helps/HelpForm.aspx?HelpNo=256&IdField=hdProdID&TextField=hdProdDescr&TextAlso=T&SearchOn=","_blank","toolbars=no, scrollbars, status=no, width=360, height=360");
		    }

		function CallEntryForm()
            {
                var jProdID = document.Form1.hdProdID.value
                    if (jProdID != '')
                        LoadStyleEntry('', jProdID);
                        
                document.Form1.hdProdID.value = '' ;
                document.Form1.hdProdDescr.value = '' ;
            } 
        // -----------------------------------------------------------------------------------------
                
	    function LoadStyleEntry(pRowID, jProductID)
		    {
			    window.open("CatalogItemEntry.aspx?OptionID=<%=strOptionID%>&pRowID=" + pRowID + "&intMode=" + ( (IsBlank(pRowID)) ? 1 : 2) + "&ProdID="+jProductID+"");       //,"_blank","toolbar=no,scrollbars, status=yes, width=900, height=500");
		    }

		function ShowReport()	
		    {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=011&OptionID=<%=strOptionID%>&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=&SearchText=&SearchGo=") ;
		    }		
			
		function Criteria()
		    {
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=011&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=btnSearchGo") ;
		    }	            
	    function openComment(StyleHdrID)
		    {
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+StyleHdrID+"&ContextType=11","_blank","");//"toolbar=no, status, scrollbar"); 
		    }

        function Close()
		    {
			    window.close();
		    }
				
    	function pload()
			{
             InitJS('ItemMasterNAV', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
			}
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>


			<%
	  			Dim blnDelRight, blnEnableRight, blnDisableRight as Boolean
				blnDelRight	 = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "021")
				blnEnableRight  = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "026")
				blnDisableRight = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "027")
			%>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
                <tr class="GroupHead" height="22" >
					<td colspan="4" style="height: 22px">Style Library</td>
                    <td align="right">
                    <%If intOpenMode <> 1 Then %>
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
                    <%End If %>
                    &nbsp;</td>
				</tr>
				<tr style="height:24">
					<td noWrap align="left">&nbsp;Search</td> 
					<TD>
						<input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						<input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
						<input id="btnAdvSearch" class="InputButtonBorder XXSmall" style="width: 80px;height: 20px" type="button" value="Adv Search" name="btnAdvSearch" onclick="javascript:Criteria()" />
					</td>
				    <td noWrap align='left'>&nbsp;<%=IIf(dtMaterial.Rows.Count > 0, "Page ", "")%>&nbsp;
                        <input type="hidden" id="hdSelectedPage" name="hdSelectedPage" value='<%= intSelectedPage %>' />
                        <asp:label id="PageNo" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Green"></asp:label>&nbsp;
                        <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="<" name="btnPageBack" runat="server" />
                        <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value=">" name="btnPageNext" runat="server" />
                        &nbsp;&nbsp;
                    </td>
					<td align='right'>&nbsp;
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
						        Response.Write("<input id='btnStyle' class='InputButtonBorder XXSmall' onclick='CallProdHelp()' type='button' value='Add' name='btnStyle' style='WIDTH: 60px; HEIGHT: 20px' tabindex='44' />")
						    End If
						    If CommonFxn.GetOption("401037") Then
						        Response.Write("<input id='btnListing' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Listing' name='btnListing' onclick='javascript:ShowReport()' TabIndex='98' />")
						    End If
						%>
					</td>
				</tr>
			</table>

			<%
			    Dim intIncr, intEnable, intDisable, intLoop As Integer
			     Dim intStartRow As Integer
			    Dim strAnchorString, strSubAnchorString, strLastRowID, strValue, strValue1 As String
			    Dim blnSetRepeat as Boolean
			    
			    Dim intAllCommentCount, intUnreadCommentCount as Integer
                Dim strValue2 as String
			    '-------------------------------------------------------------------------------

			    If Not IsNothing(DtMaterial) Then
			        If DtMaterial.Rows.Count > 0 Then

			            'dRow = dtMaterial.Select("SubRowID <> ''")
			
			            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
    			        ''-------------Heading -------------------------------------
			            Response.Write("<tr height='24'>")
			            Response.Write("<td width='6%' colspan='6' nowrap align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderTopSilver Bold XXSmall'>Item<br />Code</td>")
			            Response.Write("<td width='30%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Description</td>")
		                Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Category</td>")
		                Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Sub Category</td>")
		                Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Product</td>")
			           ' Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Size Group</td>")

			            'If dRow.Length > 0 Then
			               ' Response.Write("<td width='20%' colspan='3' nowrap align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Sub-Item</td>")
			           ' End If
                      If (blnEnableRight or blnDisableRight or blnDelRight) And DtMaterial.Rows.Count > 0 Then
                         Response.Write("<td width='1%' nowrap align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
						   If DtMaterial.rows.count > 1 Then
			                    Response.Write("<br><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
						    End If
						 Response.Write("</td>")
					    End If			        
			          Response.Write("</tr>")
    			        ''--------- End Heading --------------------------------------

			            intIncr = 0 : strLastRowID = "" : blnSetRepeat = False
			            intStartRow = (intSelectedPage * intPageSize)
			            
                        For intLoop = intStartRow To DtMaterial.Rows.Count - 1
                             If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
			           
			                strAnchorString = "javascript:LoadStyleEntry(" & Chr(34) & dtMaterial.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & Chr(34) & ")"
			                ''trSubAnchorString = "javascript:LoadStyleEntry(" & Chr(34) & dtMaterial.Rows(intLoop).Item("SubRowID") & Chr(34) & "," & Chr(34) & Chr(34) & ")"
			                blnSetRepeat = IIf(strLastRowID = dtMaterial.Rows(intLoop).Item("pRowID"), True, False)
    		                
			                Response.Write("<tr>")
			                ' Item No.
			                Response.Write("<td class='BorderLeftSilver BorderRight " & IIf(blnSetRepeat, "", "BorderTopSilver") & "' align='left' valign='top'>")
			                Response.Write("<a class='AncHomePage' " & IIf(dtMaterial.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then
			                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
			                        Response.Write(Trim(dtMaterial.Rows(intLoop).Item("ItemNo")))
			                    Else
			                        Response.Write(FrontObject.removeZeros(dtMaterial.Rows(intLoop).Item("ItemNo"), 2))
			                    End If
			                End If
			                Response.Write("</a>&nbsp;</td>")
    				        
			                ' Image Icon
			                Response.Write("<td valign='top' align='center' nowrap class='BorderRight " & IIf(blnSetRepeat, "", "BorderTopSilver") & "'>")
			                If Trim(dtMaterial.Rows(intLoop).Item("ImageName")) <> "" And Not blnSetRepeat Then
			                    If Trim(dtMaterial.Rows(intLoop).Item("FileIcon")) <> "" Then
			                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtMaterial.Rows(intLoop).Item("FileIcon"))
			                    Else
			                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/jpeg.gif"
			                    End If
			                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtMaterial.Rows(intLoop).Item("ImageName"))
			                    
			                    Response.Write("<img style='CURSOR: pointer' alt='" & UCase(Trim(dtMaterial.Rows(intLoop).Item("ImageExtn"))) & " Image' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>")
			                Else
			                    Response.Write("&nbsp;")
			                End If
			                Response.Write("</td>")
        	                
			                ' Color Code
			                Response.Write("<td valign='middle' align='center' nowrap class='BorderRight " & IIf(blnSetRepeat, "", "BorderTopSilver") & "'>")
			                If Not blnSetRepeat And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0 Then
			                    strValue = IIf(dtMaterial.Rows(intLoop).Item("ColorID") = 2, "green", IIf(dtMaterial.Rows(intLoop).Item("ColorID") = 1, "yellow", "red"))
			                    Response.Write("<div valign='middle' style='Font-size: 6px; background-color:" & strValue & "' >&nbsp;&nbsp;</div>")
			                Else
			                    Response.Write("&nbsp;")
			                End If
			                Response.Write("</td>")
                            
			                ' Comments
			                Response.Write("<td valign='middle' align='center' nowrap class='BorderRight " & IIf(blnSetRepeat, "", "BorderTopSilver") & "'>")
			                If Not blnSetRepeat Then
			                    strValue = "javascript:openComment(" & Chr(34) & dtMaterial.Rows(intLoop).Item("pRowID") & Chr(34) & ")"
			                    intAllCommentCount = 0 : intUnreadCommentCount = 0
			                    strValue1 = POFxn.GetCommentIcon("11", Trim(dtMaterial.Rows(intLoop).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
			                    strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
			                    Response.Write("&nbsp;<img style='CURSOR: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
			                Else
			                    Response.Write("&nbsp;")
			                End If
			                Response.Write("</td>")
			                
			                ' Enclosures
			                Response.Write("<td valign='top' align='center' nowrap class='BorderRight " & IIf(blnSetRepeat, "", "BorderTopSilver") & "'>")
			                If Not blnSetRepeat Then
			                    strValue = strAnchorString
			                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"
			                    If dtMaterial.Rows(intLoop).Item("EnclCount") > 0 Then
			                        strValue1 &= "icon_saveall.gif"
			                    Else
			                        strValue1 &= "icon_saveallempty.gif"
			                    End If
			                    Response.Write("<img style='CURSOR: pointer' alt='" & Format(dtMaterial.Rows(intLoop).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='" & strValue & "'>")
			                Else
			                    Response.Write("&nbsp;")
			                End If
			                Response.Write("</td>")

    				        
			                ' Intro Code
			                Response.Write("<td class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & "' align=left valign=top>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                'If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("SourceID"))
			                If Not blnSetRepeat Then Response.Write(FrontObject.removeZeros(dtMaterial.Rows(intLoop).Item("SourceID"), 3))
			                Response.Write("</a>&nbsp;</td>")
    				        
			                ' Description
			                Response.Write("<td valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questions XXSmall'>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("ItemDescr"))
			                Response.Write("</a>&nbsp;</td>")

			                ' Category
			                Response.Write("<td valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questions XXSmall'>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("CatgDescr"))
			                Response.Write("</a>&nbsp;</td>")

			                ' Sub - Category
			                Response.Write("<td valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questions XXSmall'>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("SCatgDescr"))
			                Response.Write("</a>&nbsp;</td>")

			                ' Product
			                Response.Write("<td valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questions XXSmall'>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("ProdDescr"))
			                Response.Write("</a>&nbsp;</td>")

			                ' Size Group
			                ' Response.Write("<td valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questions XXSmall'>")
			                'Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                'If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("SizeDescr"))
			                ' Response.Write("</a>&nbsp;</td>")


			                ' Sub Item Description
			                'If dRow.Length > 0 Then
			                'If Trim(dtMaterial.Rows(intLoop).Item("SubRowID")) = "" Then
			                ' esponse.Write("<td width='20%' colspan='3' class='silver BorderRightSilver " & IIf(blnSetRepeat, "BorderTop", "BorderTopSilver") & "' align='left' valign='top'>")
			                ' esponse.Write("&nbsp;</td>")
			                'Else 
			                ' ' Sub Item No.
			                ' Response.Write("<td width='2%' class='BorderRight " & IIf(blnSetRepeat, "BorderTop", "BorderTopSilver") & "' align='left' valign='top'>")
			                ' Response.Write("<a class='AncHomePage XXSmall' href='" & strSubAnchorString & "'>")
			                ' Response.Write(FrontObject.removeZeros(dtMaterial.Rows(intLoop).Item("SubItemNo"), 2))
			                ' Response.Write("</a>&nbsp;</td>")

			                ' ' Sub Description
			                ' Response.Write("<td width='16%' class='BorderRight " & IIf(blnSetRepeat, "BorderTop", "BorderTopSilver") & "' align='left' valign='top'>")
			                ' Response.Write("<a class='questions XXSmall' href='" & strSubAnchorString & "'>")
			                ' Response.Write(dtMaterial.Rows(intLoop).Item("SubItemDescr"))
			                ' Response.Write("</a>&nbsp;</td>")

			                ' ' Sub Qty
			                ' Response.Write("<td width='2%' class='BorderRightSilver " & IIf(blnSetRepeat, "BorderTop", "BorderTopSilver") & "' align='left' valign='top'>")
			                ' Response.Write("<a class='questions XXSmall' href='" & strSubAnchorString & "'>")
			                ' Response.Write(Format(dtMaterial.Rows(intLoop).Item("SubQty"), "0"))
			                ' Response.Write("</a>&nbsp;</td>")
			                'End If
			                'End If

			                ' Remove Checkbox
			                If blnEnableRight Or blnDisableRight Or blnDelRight Then
			                    Response.Write("<td valign=top align=center class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & "'>&nbsp;")
			                    If Not blnSetRepeat Then Response.Write("<input type='checkbox' id='chkRemAdd' name='chkRemAdd' value='" & dtMaterial.Rows(intLoop).Item("pRowID") & "|" & FrontObject.removeZeros(dtMaterial.Rows(intLoop).Item("ItemNo"), 2) & "'>")
			                    Response.Write("&nbsp;</td>")
			                End If

			                Response.Write("</tr>")

			                strLastRowID = dtMaterial.Rows(intLoop).Item("pRowID")

			                intIncr += 1
			                If dtMaterial.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
			                If dtMaterial.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1
			            Next

				        Response.Write("</table>")
				        Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
			            Response.Write("<tr><td colspan='2' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
			            
			            Response.Write("<tr>")
			            Response.Write("<td class='XXSmall Italic BorderPageBottom questext2'>")
						    Response.Write("&nbsp;Click <big>Style No.</big>to see Style Details,")
						    Response.Write("&nbsp;<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/jpeg.gif" & "' /> opens Style picture.")
						    'Lalit      27-May-2008         Modification        To Show Comment Legends     CCRWU
						    ''Response.Write("&nbsp;<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif" & "' /> opens Comments,")
			            Response.Write("&nbsp;&nbsp;&nbsp;<img alt='No Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />No Comments&nbsp;")
			            Response.Write("&nbsp;<img alt='Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />Comments&nbsp;")
			            Response.Write("&nbsp;<img alt='Comments Unread' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />Comments Unread&nbsp;")
						    '-----------------------------------------------------------------------------------------
			        	Response.Write("</td>")
			            Response.Write("<td class='BorderPageBottom' align=right valign=top>")
			            %> 
					        <%if blnEnableRight And intDisable > 0 then%>
						        <input id='ButtEnable' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Enable' name='ButtEnable' runat='server' />
					        <%end if
					        if blnDisableRight and intEnable > 0 then%>
						        <input id='ButtDisable' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Disable' name='ButtDisable' runat='server' />
					        <%end if
					        If blnDelRight And intIncr > 0 then%>
						        <input id='ButtRemove' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Remove' name='ButtRemove' runat='server' />
					        <%end if
			        	Response.Write("</td>")
			            Response.Write("</tr>")
			            
				        Response.Write("</table>")
			        End If
			    End If                  ' IsNothing(DtMaterial)
			%>
			<!---------------------------------------------------------->
			<input id="hdLoadStyleID" type="hidden" name="hdLoadStyleID" />
			<input type='hidden' id = 'hdParam' name='hdParam' value='<%=strParamString%>' />
			<input type='hidden' id = 'hdParamText' name='hdParamText' value='<%=strParamText%>' />
			<input type="text" name="hdProdID" id="hdProdID" style="width:0px; height :0px" />
			<input type="text" name="hdProdDescr" id="hdProdDescr" style="width:0px; height :0px"  onfocus="CallEntryForm()"/>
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
