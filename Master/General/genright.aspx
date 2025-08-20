<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GenRight" CodeFile="GenRight.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
	<head id="hdrGenRight" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" rel="stylesheet" type="text/css" runat="server" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
    </head>
	<body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" runat="server">
        <div id="divGenRight" runat="server">
		<script  type = "text/javascript"  language="javascript">	        
//	function callframe(jprowid)
//		{		
//		 var strPar;
//		 strPar = 'GenID=<%=strgenID%>&MainID=<%=strMainID%>';
//		 strPar = strPar + ((jprowid=='ADD') ? '' : '&pRowID='+jprowid);		
//		 strPar = strPar + '&GenTypeID=<%=StrGenTypeID%>&OptionID=<%=StrOptionID%>&Privilege=<%=intIsPrivilege%>';

//		 if(<%=intIsPrivilege%> > 0)
//			strPar = strPar + '&CommunityID=<%=strCommunityID%>';
//		 else
//			strPar = strPar + '&CommunityID = ';
//			
//		 strPar = strPar + ((jprowid=='ADD') ? '&mode=1' : '&mode=0');				
//		  if(IsBlank('jprowid') && IsBlank('<%=strgenID%>'))
//		  {
//		  } 
//		  else OpenFormParamEx('<%=strDetailForm%>', strPar,<%=strWindowFormat%>, '');
//          //window.open("<%=strDetailForm%>" + strPar,<%=strWindowFormat%>);			
//		}
		
//	function OpenRQBE(intid)
//		{
//			//window.open(jRootPath +"/Helps/MyRQBE.aspx?Helpid=<%=intHelpID%>","_blank","Toolbar=no, scrollbars, width=600, height=200");
//            OpenFormParamEx(jRootPath + "/" + "Helps/MyRQBE.aspx", "Helpid=<%=intHelpID%>", "_blank", "Toolbar=no, scrollbars, width=600, height=200", '');
//		}
    
//    function ShowReport(Purpose)	
//		{
//		    if (Purpose == '1') //Listing
//		        {
//		            //window.open(jRootPath +"/Reports/DtToHtml.aspx?ParamInfo=<%="GEN" & strGenID & "|" & strMainID%>&OptionID=<%=strOptionID%>&setdefValue=&SetText=&SearchID=&SearchText=&SearchGo=") ;
//                    OpenFormParamEx(jRootPath + "/" + "Reports/DtToHtml.aspx", "ParamInfo=<%="GEN" & strGenID & "|" & strMainID%>&OptionID=<%=strOptionID%>&setdefValue=&SetText=&SearchID=&SearchText=&SearchGo=", "_blank", '', '');
//		        }
//		}		
		
//	function pload(intAction)
//		{
//			switch (intAction) {
//				case 1:		// If anything is removed					
//					//parent.GenLeftN.location="GenLeftN.aspx?GenID=<%=strGenID%>&MainID=<%=StrmainID%>&pRowID=<%=StrpRowID%>&GenTypeID=<%=StrGenTypeID%>&OptionID=<%=strOptionID%>";
//					break;
//				default:		
//					if(GetObjectByID('txtSearch')!=null)
//						//document.Form1.txtSearch.focus();
//                        SetAttributeByID('txtSearch', '', 'focus', '');
//				}
//		       
//                    If Trim(strRemoveStatus) <> "" Then
//                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
//                    End If
//            
//		}
		
		</script>
        </div>
         <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager> 
			<table style="LEFT: 0px; POSITION: absolute; TOP: 0px" cellspacing="0" cellpadding="2" width="100%" border="0">
				<tr class='<%=Iif(intOpenMode <> 1,"GroupHead","silver")%>'>
					<td noWrap align="left" colspan="3" height="22" class='<%=Iif(intOpenMode <> 1,"GroupHead","AncHomePage")%>'>
						&nbsp;<%=Left(trim(strheading),57) & Iif(Len(trim(strheading))>57,"...","")%>
					</td>
					<td valign="middle" noWrap  align="right">&nbsp;
							<%if intOpenMode <> 1 then%>
								<input name="btnbck" id="btnbck" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" />
							<%End if%>
						&nbsp;
					</td>
                     <td valign="middle" noWrap align="right" style="padding-right:20px;">
                        <a id="btnUnitConversion" class='silver AncHomePage' runat="server" href="javascript:OpenFormParamEx('GenDetailUnitConversion.aspx','OptionID=301095000&GenID=050','','toolbar=no, status=yes, scrollbars=yes, height=200',0)">Unit Conversion</a>                           
                    </td>
                   
				</tr>
				<tr>
					<td valign="middle" noWrap align="left" width="1%">
						&nbsp;Search&nbsp;
					</td>
					<td valign="middle" noWrap align="left">
						<input id="txtSearch" name="txtSearch" class="inputText" style="WIDTH: 140px; HEIGHT: 22px" type="text" size="11" runat="server"/>&nbsp;
						<input id="buttGo" name="buttGo" class="InputButtonBorder XXSmall" style="WIDTH: 24px; HEIGHT: 18px" type="button" value="Go" runat="server"/>&nbsp;
					</td>
					<td valign="middle" noWrap align="left">
						<%if cboCommunity.Visible then%>
							Community:&nbsp;<asp:dropdownlist id="cboCommunity" runat="server" Height="25" Font-Size="XX-Small" Width="140px" AutoPostBack="true"></asp:dropdownlist>&nbsp;&nbsp;&nbsp;
						<%End if%>
					</td>
					
                    <td noWrap align='center'>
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
                        <input type='submit' id='btnPageReload' name='btnPageReload' runat='server' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
                        <input type='submit' id='btnBulkUpdate' name='btnBulkUpdate' runat='server' value='' style='width: 0px;height: 0px; visibility:hidden' />
					    &nbsp; 
                    </td>
                    <td valign="middle" noWrap align="right">&nbsp;
						<% 
						    If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001", strGenID & "|") Then
						        
						        Response.Write("<input name='buttAdd' id='buttAdd' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Add' onclick='callframe(" & Chr(34) & "ADD" & Chr(34) & ")' />")
						    End If
						%>
                        <%
                           strVal = "jsOpenReport(" & Chr(34) & "GEN" & strGenID & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", 1, 0, 0, 0, " _
               & Chr(34) & Chr(34) & ", " _
               & Chr(34) & Chr(34) & "," _
               & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," _
               & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," _
               & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," _
               & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                           
                            Response.Write("<input id='btnListing' name='btnListing' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Listing' onclick='javascript:" & strVal & "' tabIndex='98' />")
                             %>
					</td>
					</tr>
				<%
			If Not IsNothing(Gentable) then
				If Gentable.rows.count > 0 Then
					' ----- Initializing variables to implement rights					
  						Dim blnDelRight, blnEnableRight, blnDisableRight as Boolean
						blnDelRight	 = CommonFxn.Getoption(trim(Mid(strOptionID,1,6)) & "021", strGenID & "|")
						blnEnableRight  = CommonFxn.Getoption(trim(Mid(strOptionID,1,6)) & "026", strGenID & "|")
						blnDisableRight = CommonFxn.Getoption(trim(Mid(strOptionID,1,6)) & "027", strGenID & "|")
  					' ---- End Initializing variables to implement rights					
					%>
				<tr>
					<td colspan="5" align="left" valign="top">
						<table cellspacing="0" cellpadding="2" width="100%" border="0" >
							<tr>
								<td class="silver BorderRightWhite questext2 Bold XXSmall"  align="center" valign="middle"><%=strMainCaption%></td>
								<% if trim(strSubCaption) <> "" Then %>
									<td class="silver BorderRightWhite questext2 Bold XXSmall"  align="center" valign="middle"><%=strSubCaption%></td>
								<%end if%>

								<% if trim(strAliasCaption) <> "" Then %>
									<td class="silver BorderRightWhite questext2 Bold XXSmall" align="center" valign="middle"><%=strAliasCaption%></td>
								<%end if%>
							
								<td class="silver BorderRightWhite questext2 Bold XXSmall" align="center" valign="middle">&nbsp;Select
									<%If Gentable.rows.count > 1 And (blnDelRight or blnEnableRight or blnDisableRight) then%>
										&nbsp;<br />
                                       <%Response.Write("&nbsp;&nbsp;<input type='checkbox' id='chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")%>
									<%End if%>
									&nbsp;
								</td>
							</tr>
							<%
							    Dim intIncr, intLoop, introw, intdisable, iCheckbox, intEnable As Integer
							    Dim strAnchString As String
							    intIncr = 0
							    iCheckbox = 0
							    introw = (intSelectedPage * intPageSize)
							    For intLoop = introw To GenTable.Rows.Count - 1
							        If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
							        strAnchString = "javascript:callframe(" & Chr(34) & GenTable.Rows(intLoop).Item("pGenRowID") & Chr(34) & ")"
							        Response.Write("<tr>")
							        Response.Write("<td align=left valign=top class='BorderLeft BorderRight BorderBottom'>")
								
							        ' Display Icon of the Attachment
							        If Trim(GenTable.Rows(intLoop).Item("ImageIcon")) <> "" _
							          And UCase(Dir(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Images\" & Trim(GenTable.Rows(intLoop).Item("ImageIcon")))) = UCase(Trim(GenTable.Rows(intLoop).Item("ImageIcon"))) Then
							            Response.Write("<img src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "Images/" & Trim(GenTable.Rows(intLoop).Item("ImageIcon")) & "'>&nbsp;")
							        End If
							        If strGenID = "035" And GenTable.Rows(intLoop).Item("NumVal1") = 1 Then
							            Response.Write("<a class='AncHomePage' href='" & strAnchString & "' style='" & IIf(GenTable.Rows(intLoop).Item("recEnable") = 0, "TEXT-DECORATION: line-through; ", "") & "'>" & Replace(GenTable.Rows(intLoop).Item("MainDescr"), "'", "&#39;") & "&nbsp;Set</a>&nbsp;</td>")
							        Else
							            Response.Write("<a class='AncHomePage' href='" & strAnchString & "' style='" & IIf(GenTable.Rows(intLoop).Item("recEnable") = 0, "TEXT-DECORATION: line-through; ", "") & "'>" & Replace(GenTable.Rows(intLoop).Item("MainDescr"), "'", "&#39;") & "</a>&nbsp;</td>")
							        End If
							        If Trim(strSubCaption) <> "" Then
							            Response.Write("<td align=left valign=top class='BorderRight BorderBottom'><a class='AncHomePage' href='" & strAnchString & "'>" & Replace(GenTable.Rows(intLoop).Item("SubDescr"), "'", "&#39;") & "</a>&nbsp;</td>")
							        End If
							        If Trim(strAliasCaption) <> "" Then
							            Response.Write("<td align=left valign=top class='BorderRight BorderBottom'><a class='AncHomePage' href='" & strAnchString & "'>" & Replace(GenTable.Rows(intLoop).Item("Abbrv"), "'", "&#39;") & "</a>&nbsp;</td>")
							        End If

							        Response.Write("<td align=center valign=top class='BorderRight BorderBottom'>&nbsp;")
							        If blnDelRight Or blnEnableRight Or blnDisableRight Then
							            Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & GenTable.Rows(intLoop).Item("pGenRowID") & "|" & Replace(GenTable.Rows(intLoop).Item("MainDescr"), "'", "&#39;") & "' />")
							            iCheckbox += 1
							        End If
							        Response.Write("&nbsp;</td></tr>")

							        If GenTable.Rows(intLoop).Item("recEnable") = 1 Then intEnable = +1
							        If GenTable.Rows(intLoop).Item("recEnable") = 0 Then intdisable = +1
							        intIncr = intIncr + 1
							    Next
							%>
                           
						</table>
					</td>
				</tr>
				<tr>
					<td colspan="5" align="right" valign="top">
							<%if blnEnableRight And intdisable > 0 then%>
                                <%Response.Write("<input type='button' id='ButtEnable' name='ButtEnable' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(2,'Enable')" & Chr(34) & "; />&nbsp;")%>
							<%end if
							if blnDisableRight And intEnable > 0 then%>
                                <%Response.Write("<input type='button' id='Buttdisable' name='Buttdisable' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(1,'Disable')" & Chr(34) & "; />&nbsp;")%> 
							<%end if
							If blnDelRight And intIncr > 0 then%>
                                <%Response.Write("<input type='button' id='Buttremove' name='Buttremove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete')" & Chr(34) & "; />&nbsp;") %>
							<%end if
							%>
                           <%  Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value=" & iCheckbox & "'/>")%> 
                               <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
	                           <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />
					</td>
				</tr>
				<%End if%>
				<%End if%>
			</table>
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
			<input id="hdRQBEstr" type="hidden" name="hdRQBEstr" value="<%=strRQBEstr%>"/>
			<input id="hdRQBEval" type="hidden" name="hdRQBEval" value="<%=strRQBEval%>"/>
		</form>
	</body>
</html>
