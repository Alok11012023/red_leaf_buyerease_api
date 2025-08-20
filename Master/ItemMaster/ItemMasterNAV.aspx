<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ItemMasterNAV" CodeFile="ItemMasterNAV.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
	<head runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server" >
    <script type="text/javascript" language="javascript">
    function PageNext() {
          var intselectPage=parseInt(GetValueByID('hdSelectedPage'));
           var intPageSize=<%= intTotalPages%>;
            if (intselectPage<intPageSize)
             {
             intselectPage=intselectPage+1;
             SetValueByID('hdSelectedPage', '', intselectPage);
              }
              }

          function PageBack() {
         
          var intselectPage=parseInt(GetValueByID('hdSelectedPage'));
             if(intselectPage>0)
                   {
                 intselectPage=intselectPage-1;
              SetValueByID('hdSelectedPage', '', intselectPage);
               }
                }
    </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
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
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:CloseME()"/>&nbsp;
                    <%End If %>
                    &nbsp;</td>
				</tr>
				<tr style="height:24">
					<td noWrap align="left">&nbsp;Search</td> 
					<td>
						<asp:dropdownlist id="cboSearchType" AutoPostBack="False" runat="server" Font-Size="X-Small" Width="120px" Height="22"></asp:dropdownlist>
						<input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						<input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
				        <%
				            sValue = "jsOpenReport(" & Chr(34) & "011" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
				                & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
				                & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
				                & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
				            Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
				               & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                        %>
					</td>
				    <td noWrap align='left'>
                         <%
                             Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                             Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                             If intTotalPages > 1 And intSelectedPage > 0 Then %>
                              
                             <asp:Button ID="btnPageBack" runat="server" Text="<"  class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' OnClientClick="PageBack()"/>
                            <% End If
                             If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then%> 
                                 
                                 <asp:Button ID="btnPageNext" runat="server" Text=">"  class="InputButtonBorder XXSmall" style="width:24px;height: 20px; margin-left: 4px;" OnClientClick="PageNext()"/>
                             <%End If
					        
                             Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                             Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
						%>  
                        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
                        <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
					     
					    &nbsp; 
                    </td>
					<td align='right'>&nbsp;
						<%
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
						        'OpenFormParamEx(jRootPath + "/" + "helps/HelpForm.aspx", "HelpNo=256&IdField=hdProdID&TextField=hdProdDescr&TextAlso=T&SearchOn=", "_blank", "toolbars=no, scrollbars, status=no, width=360, height=360", '');
						        Response.Write("<input id='btnStyle' class='InputButtonBorder XXSmall' onclick='javascript:jsOpenHelp(" & Chr(34) & "256" & Chr(34) & "," & Chr(34) & "hdProdDescr" & Chr(34) & "," & Chr(34) & "hdProdID" & Chr(34) & ")' type='button' value='Add' name='btnStyle' style='WIDTH: 60px; HEIGHT: 20px' tabindex='44' />")
						    End If
						    If CommonFxn.GetOption("401037") Then
						        sValue = "jsOpenReport(" & Chr(34) & "011" & Chr(34) & ", " & Chr(34) & "401037000" & Chr(34) & ", 0, 0, 0, 0, " _
						                              & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
						                              & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
						        Response.Write("<input type='button' id='btnListing' name='btnListing' value='Listing' onclick='javascript:" & sValue & "' TabIndex='98' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />")
						    End If
						%>
					</td>
				</tr>
			</table>

			<%
			    Dim intIncr, intEnable, intDisable, intLoop, iCheckbox As Integer
			     Dim intStartRow As Integer
			    Dim strAnchorString, strSubAnchorString, strLastRowID, strValue, strValue1, strTooltip As String
			    Dim blnSetRepeat as Boolean
			    
			    Dim intAllCommentCount, intUnreadCommentCount as Integer
                Dim strValue2 as String
			    '-------------------------------------------------------------------------------

			    If Not IsNothing(DtMaterial) Then
			        If DtMaterial.Rows.Count > 0 Then

			            dRow = dtMaterial.Select("SubRowID <> ''")
			
			            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
    			        ''-------------Heading -------------------------------------
			            Response.Write("<tr height='24'>")
			            Response.Write("<td width='6%' colspan='6' nowrap align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderTopSilver Bold XXSmall'>Item<br />Code</td>")
			            Response.Write("<td width='30%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Description</td>")
		                Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Category</td>")
		                Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Sub Category</td>")
		                Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Product</td>")
			            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Size Group</td>")

			            If dRow.Length > 0 Then
			                Response.Write("<td width='20%' colspan='3' nowrap align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Sub-Item</td>")
			            End If
                        If (blnEnableRight or blnDisableRight or blnDelRight) And DtMaterial.Rows.Count > 0 Then
                            Response.Write("<td width='1%' nowrap align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
						    If DtMaterial.rows.count > 1 Then
			                    Response.Write("<br/><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
						    End If
						    Response.Write("</td>")
					    End If			        
			            Response.Write("</tr>")
    			        ''--------- End Heading --------------------------------------
                        iCheckbox = 0
			            intIncr = 0 : strLastRowID = "" : blnSetRepeat = False
			            intStartRow = (intSelectedPage * intPageSize)
			            
                        For intLoop = 0 To DtMaterial.Rows.Count - 1
			                'If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
			                'jsCallMasterForm('ITEM_PROD_HELP', pRowID, jProductID, ((IsBlank(pRowID)) ? 1 : 2), =strOptionID)
			                strAnchorString = "javascript:jsCallMasterForm(" & Chr(34) & "ITEM_PROD_HELP" & Chr(34) & "," & Chr(34) & dtMaterial.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & IIf (dtMaterial.Rows(intLoop).Item("pRowID") = "",1,2) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"
			                'strAnchorString = "javascript:LoadStyleEntry(" & Chr(34) & dtMaterial.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & Chr(34) & ")"
			                strSubAnchorString = "javascript:jsCallMasterForm(" & Chr(34) & "ITEM_PROD_HELP" & Chr(34) & "," & Chr(34) & dtMaterial.Rows(intLoop).Item("SubRowID") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & IIf(dtMaterial.Rows(intLoop).Item("pRowID") = "", 1, 2) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"
			                'strSubAnchorString = "javascript:LoadStyleEntry(" & Chr(34) & dtMaterial.Rows(intLoop).Item("SubRowID") & Chr(34) & "," & Chr(34) & Chr(34) & ")"
			                blnSetRepeat = IIf(strLastRowID = dtMaterial.Rows(intLoop).Item("pRowID"), True, False)
    		                strTooltip = ""
    		                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 And Not IsDbNull(dtMaterial.Rows(intLoop).Item("StatusDate")) Then
                                strToolTip = "title='header=[" & Iif(dtMaterial.Rows(intLoop).Item("recEnable") = 1,"Re-continued","Dis-continued") & "] " _
                                    & " body=[On: " & CommonFxn.DateCheck.DateToString(dtMaterial.Rows(intLoop).Item("StatusDate"),intDtFormat, True) & " " _
                                    & "<br />As: " & Replace(Trim(dtMaterial.Rows(intLoop).Item("StatusChangeDescr")),"'","&#039;") & "]'"
                            End If

			                Response.Write("<tr>")
			                ' Item No.
			                Response.Write("<td  " & strToolTip & " class='BorderLeftSilver BorderRight " & IIf(blnSetRepeat, "", "BorderTopSilver") & "' align='left' valign='top'>")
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
			                Response.Write("<td valign='top' align='center' nowrap class='BorderRight " & IIf(blnSetRepeat, "", "BorderTopSilver") & "'>")
			                If Not blnSetRepeat Then
			                    strValue1 = Trim(dtMaterial.Rows(intLoop).Item("IntroCode"))
			                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
			                        strValue1 = IIf(Trim(strValue1) <> "", " (", "") & Trim(dtMaterial.Rows(intLoop).Item("ItemNo")) & IIf(Trim(strValue1) <> "", ")", "")
			                    Else
			                        strValue1 = IIf(Trim(strValue1) <> "", " (", "") & FrontObject.removeZeros(dtMaterial.Rows(intLoop).Item("ItemNo"), 2) & IIf(Trim(strValue1) <> "", ")", "")
			                    End If
			                    strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtMaterial.Rows(intLoop).Item("pRowID")) & Chr(34) & "," & Chr(34) & "11" & Chr(34) & "," & Chr(34) & "Item " & FrontObject.FixURL(strValue1, False) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"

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

			                strTooltip = ""
			                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
			                    strValue1 = Trim(dtMaterial.Rows(intLoop).Item("IntroCode"))
			                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
			                        strValue = IIf(Trim(strValue1) <> "", " (", "") & Trim(dtMaterial.Rows(intLoop).Item("ItemNo")) & IIf(Trim(strValue1) <> "", ")", "")
			                    Else
			                        strValue = IIf(Trim(strValue1) <> "", " (", "") & FrontObject.removeZeros(dtMaterial.Rows(intLoop).Item("ItemNo"), 2) & IIf(Trim(strValue1) <> "", ")", "")
			                    End If
			                    strValue1 = ""
			                    If Trim(dtMaterial.Rows(intLoop).Item("IntroCode2")) <> "" Then strValue1 &= "<b>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~21") & ":</b> " & Replace(Trim(dtMaterial.Rows(intLoop).Item("IntroCode")), "'", "&#039;") & "<br />"
			                    If Trim(dtMaterial.Rows(intLoop).Item("ItemBriefDescr")) <> "" Then strValue1 &= "<b>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22") & ":</b> " & Replace(Trim(dtMaterial.Rows(intLoop).Item("ItemBriefDescr")), "'", "&#039;") & "<br />"
			                    If Trim(dtMaterial.Rows(intLoop).Item("SeasonDescr")) <> "" Then strValue1 &= "<b>Season:</b> " & Replace(Trim(dtMaterial.Rows(intLoop).Item("SeasonDescr")), "'", "&#039;") & "<br />"
			                    If Trim(dtMaterial.Rows(intLoop).Item("ThemeDescr")) <> "" Then strValue1 &= "<b>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25") & ":</b> " & Replace(Trim(dtMaterial.Rows(intLoop).Item("ThemeDescr")), "'", "&#039;") & "<br />"
			                    If Trim(dtMaterial.Rows(intLoop).Item("BrandDescr")) <> "" Then strValue1 &= "<b>Brand:</b> " & Replace(Trim(dtMaterial.Rows(intLoop).Item("BrandDescr")), "'", "&#039;") & "<br />"
			                    If Trim(dtMaterial.Rows(intLoop).Item("ClassificationDescr")) <> "" Then strValue1 &= "<b>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26") & ":</b> " & Replace(Trim(dtMaterial.Rows(intLoop).Item("ClassificationDescr")), "'", "&#039;") & "<br />"
			                    If Trim(dtMaterial.Rows(intLoop).Item("Vendor")) <> "" Then strValue1 &= "<b>Vendor:</b> " & Replace(Trim(dtMaterial.Rows(intLoop).Item("Vendor")), "'", "&#039;") & "<br />"
			                    If Trim(dtMaterial.Rows(intLoop).Item("Customer")) <> "" Then strValue1 &= "<b>Customer:</b> " & Replace(Trim(dtMaterial.Rows(intLoop).Item("Customer")), "'", "&#039;") & "<br />"

			                    strTooltip = "title='header=[" & Replace(strValue, "'", "&#039;") & "] " _
			                        & " body=[" & Replace(strValue1, "'", "&#039;") & "]'"
			                End If

			                ' Intro Code
			                strValue = Trim(dtMaterial.Rows(intLoop).Item("IntroCode"))
			                If Trim(dtMaterial.Rows(intLoop).Item("ItemBriefDescr")) <> "" Then strValue &= " (" & Trim(dtMaterial.Rows(intLoop).Item("ItemBriefDescr")) & ")"
			                Response.Write("<td " & strTooltip & " class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & "' align=left valign=top>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(strValue)
			                Response.Write("</a>&nbsp;</td>")
    				        
			                ' Description
			                Response.Write("<td " & strTooltip & " valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questext2 XXSmall'>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("ItemDescr"))
			                Response.Write("</a>&nbsp;</td>")

			                ' Category
			                Response.Write("<td valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questext2 XXSmall'>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("CatgDescr"))
			                Response.Write("</a>&nbsp;</td>")

			                ' Sub - Category
			                Response.Write("<td valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questext2 XXSmall'>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("SCatgDescr"))
			                Response.Write("</a>&nbsp;</td>")

			                ' Product
			                Response.Write("<td valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questext2 XXSmall'>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("ProdDescr"))
			                Response.Write("</a>&nbsp;</td>")

			                ' Size Group
			                Response.Write("<td valign='top' align='left' class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & " questext2 XXSmall'>")
			                Response.Write("<a class='questions' href='" & strAnchorString & "'>")
			                If Not blnSetRepeat Then Response.Write(dtMaterial.Rows(intLoop).Item("SizeDescr"))
			                Response.Write("</a>&nbsp;</td>")


			                ' Sub Item Description
			                If dRow.Length > 0 Then
			                    If Trim(dtMaterial.Rows(intLoop).Item("SubRowID")) = "" Then
			                        Response.Write("<td width='20%' colspan='3' class='silver BorderRightSilver " & IIf(blnSetRepeat, "BorderTop", "BorderTopSilver") & "' align='left' valign='top'>")
			                        Response.Write("&nbsp;</td>")
			                    Else
			                        ' Sub Item No.
			                        Response.Write("<td width='2%' class='BorderRight " & IIf(blnSetRepeat, "BorderTop", "BorderTopSilver") & "' align='left' valign='top'>")
			                        Response.Write("<a class='AncHomePage XXSmall' href='" & strSubAnchorString & "'>")
			                        Response.Write(FrontObject.removeZeros(dtMaterial.Rows(intLoop).Item("SubItemNo"), 2))
			                        Response.Write("</a>&nbsp;</td>")

			                        ' Sub Description
			                        Response.Write("<td width='16%' class='BorderRight " & IIf(blnSetRepeat, "BorderTop", "BorderTopSilver") & "' align='left' valign='top'>")
			                        Response.Write("<a class='questext XXSmall' href='" & strSubAnchorString & "'>")
			                        Response.Write(dtMaterial.Rows(intLoop).Item("SubItemDescr"))
			                        Response.Write("</a>&nbsp;</td>")

			                        ' Sub Qty
			                        Response.Write("<td width='2%' class='BorderRightSilver " & IIf(blnSetRepeat, "BorderTop", "BorderTopSilver") & "' align='left' valign='top'>")
			                        Response.Write("<a class='questext XXSmall' href='" & strSubAnchorString & "'>")
			                        Response.Write(Format(dtMaterial.Rows(intLoop).Item("SubQty"), "0"))
			                        Response.Write("</a>&nbsp;</td>")
			                    End If
			                End If

			                ' Remove Checkbox
			                If blnEnableRight Or blnDisableRight Or blnDelRight Then
			                    Response.Write("<td valign=top align=center class='BorderRightSilver " & IIf(blnSetRepeat, "", "BorderTopSilver") & "'>&nbsp;")
			                    If Not blnSetRepeat Then
			                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
			                            Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtMaterial.Rows(intLoop).Item("pRowID") & "|" & Trim(dtMaterial.Rows(intLoop).Item("ItemNo")) & "'>")
			                        Else
			                            Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtMaterial.Rows(intLoop).Item("pRowID") & "|" & FrontObject.removeZeros(dtMaterial.Rows(intLoop).Item("ItemNo"), 2) & "'>")
			                        End If
			                    End If
			                    iCheckbox += 1
			                    'Response.Write("<input type='checkbox' id='chkRemAdd' name='chkRemAdd' value='" & dtMaterial.Rows(intLoop).Item("pRowID") & "|" & FrontObject.removeZeros(dtMaterial.Rows(intLoop).Item("ItemNo"), 2) & "'>")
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
			            Response.Write("<tr><td colspan='4' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
	            
			            Response.Write("<tr>")
			            Response.Write("<td class='XXSmall Italic BorderPageBottom'>")
			            Response.Write("&nbsp;Click <big>Style No.</big>to see Style Details,")
			            Response.Write("&nbsp;<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/jpeg.gif" & "' /> opens Style picture.")
			            Response.Write("&nbsp;&nbsp;&nbsp;<img style='CURSOR: pointer' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clipempty.gif' /><span class='questext2'>No Comments</span>&nbsp;")
			            Response.Write("&nbsp;<img style='CURSOR: pointer' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif' /><span class='questext2'>Comments</span>&nbsp;")
			            Response.Write("&nbsp;<img style='CURSOR: pointer' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clipred.gif' /><span class='questext2'>Comments Unread</span>&nbsp;")
			           
			            '-----------------------------------------------------------------------------------------
			            Response.Write("</td>")
			            Response.Write("<td class='BorderPageBottom' align=right valign=top>")
			            Response.Write("<input id='btnAddEncl' class='InputButtonBorder XXSmall' style='WIDTH: 95px; HEIGHT: 22px; margin-right: 4px' type='button' value='Upload Enclosure' name='btnAddEncl' runat='server' onclick=" & Chr(34) & "javascript:UplaodEnclo()" & Chr(34) & "; />&nbsp;")
			            %> 
					        <%if blnEnableRight And intDisable > 0 then%>
						        <input id='ButtEnable' class='InputButtonBorder XXSmall' style='width: 0px; height: 0px; display:none' type='button' value='Enable' name='ButtEnable' runat='server' />
						        <input type="button" name="btnCancelReasonEnable" id="btnCancelReasonEnable" value="Enable" class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; margin-right: 4px" onclick="CheckItemSelection('Specify Reason to ENABLE...',343,'<%=ButtEnable.ClientID%>')" />
					        <%end if
					        if blnDisableRight and intEnable > 0 then%>
						        <input id='ButtDisable' class='InputButtonBorder XXSmall' style='width: 0px; height: 0px; display:none' type='button' value='Disable' name='ButtDisable' runat='server' />
						        <input type="button" name="btnCancelReasonDisable" id="btnCancelReasonDisable" value="Disable" class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; margin-right: 4px" onclick="CheckItemSelection('Specify Reason to DISABLE...',340,'<%=ButtDisable.ClientID%>')" />
					        <%end if
					        If blnDelRight And intIncr > 0 then%>
						       <%Response.Write("<input id='ButtRemove' class='InputButtonBorder XXSmall' style='WIDTH: 80px; HEIGHT: 22px; margin-right: 4px' type='button' value='Remove' name='ButtRemove' runat='server' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")%> 
					        <%end if 
			        	        Response.Write("</td>")
					            Response.Write("<td width='70px' class='BorderPageBottom' align=right valign=top>")
					            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value=" & iCheckbox & "'/>")
					            Response.Write(" <input type='hidden' name='hdBulkActionType' id='hdBulkActionType' />")
	                            Response.Write("<input type= 'hidden' name='hdBulkActionParameter' id='hdBulkActionParameter' />")
                            If mnuBulkUpdate.DisplayVisible Then
                        %>
                        
                             <cc1:C1Menu ID="mnuBulkUpdate" runat="server" WindowCollisionDetection="true" ExpandDelay="500" CollapseDelay="400" 
                                    ClickToOpen="false"  CollapseAnimation="Fold" ExpandAnimation="UnFold" VisualStyle="ArcticFoxNew" 
                                    VisualStylePath="~/VisualStyles/" UseEmbeddedVisualStyles="False"  />
			            <%
                                 End If
			            Response.Write("</td>")
			            Response.Write("<td width='1%' class='BorderPageBottom' align=right valign=top>&nbsp;</td>")
			            Response.Write("</tr>")
			            
				        Response.Write("</table>")
			        End If
			    End If                  ' IsNothing(DtMaterial)
			%>
	        <% If lblErrorMsg.Visible Then %>
                <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
	        <% End If %>
			<!---------------------------------------------------------->
            <%
			    Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
			    Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
			%>
			<input id="hdLoadStyleID" type="hidden" name="hdLoadStyleID" />
		    <input type="hidden" id="hdReason" name="hdReason" value="" />
			<input type="text" name="hdProdID" id="hdProdID" style="width:0px; height :0px" />
			<input type="text" name="hdProdDescr" id="hdProdDescr" style="width:0px; height :0px"  onfocus="jsCallEntryForm()"/>
            <input type="hidden" name="hdBulkUpdateID" id="hdBulkUpdateID" value="" />
            <input type="text" name="hdBulkUpdateDescr" id="hdBulkUpdateDescr" runat = "server" style="width:0px; height :0px" onfocus="BulkUpdateSaveNow()"/>			    
            <input type="hidden" name="hdBulkUpdateQualifier" id="hdBulkUpdateQualifier" value="" />
		    <input id='btnBulkUpdateChangeNow' class='InputButtonBorder XXSmall' style='WIDTH: 0px; HEIGHT: 0px' type='button' value='Update' name='btnBulkUpdateChangeNow' runat='server' />

		    <input id='btnRegerateSKUNoNow' class='InputButtonBorder XXSmall' style='WIDTH: 0px; HEIGHT: 0px' type='submit' value='Update' name='btnRegerateSKUNoNow' runat='server' />
            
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
