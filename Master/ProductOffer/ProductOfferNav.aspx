<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProductOfferNav" CodeFile="ProductOfferNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrProductOfferNav" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link  id="cssLink" runat="server" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server" >
    <script type="text/javascript" language="javascript">
           

    // ================================================================
        function CallForm(jGenID,jRowID, jType)
		    {
			    switch (jGenID) {
            	    case 'Off':
            	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ProductOffer/ProductOfferEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID=" + jRowID + "&Param=");
            			    break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			            }
			    return;
    	    }
		function AddCatalog(jMode,pRowID)
			{
			    window.open("ProductOfferEntry.aspx?OptionID=<%=strOptionID%>&intMode=" + jMode + "&pRowID=" + pRowID + "");
			}
		function Criteria()
			{
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=301063000&setDefValue=<%=strParamString%>&SetText=<%=strParamText%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=btnSearchGo");
			}
  	    function checkAll(objCheck, Value2Set)
		    {
			    var I;		
			    if (objCheck.length == undefined)
					    objCheck.checked = Value2Set;
			    else					
				    for (I=0; I < objCheck.length; I++)
					    objCheck(I).checked = Value2Set;
		    }
	    function CheckOfferSelection(jConfirmMessage)
		    {
		        var i, chkCount=0;
		        if (document.Form1.chkRemove == null) return false;
			    if (document.Form1.chkRemove.length == null)
				        {
					        if (document.Form1.chkRemove.checked) chkCount += 1;
				        }
				    else
				        {
			                for (i=0;i<document.Form1.chkRemove.length;i++)
				                {
					                if (document.Form1.chkRemove[i].checked) chkCount += 1;
				                }
				        }
	            if(chkCount < 1) 
	                {
	                    alert('Select Catalog No. first');
	                    return false;
	                }
			    return ConfirmMessage(jConfirmMessage);
		    }
		function Close()
			{
				window.close();
			}
		function pload()
			{
             InitJS('ProductOfferNav', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
		        if(document.all.ifrBody != null)
		            {
				        document.all.ifrBody.height = screen.availHeight - 330;
                        document.all.ifrBody.src = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/Sample/Sample.aspx?OptionID=<%=strOptionID%>&Paraminfo=<%=strParamString%>";
                    }

			}
		
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>
		    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" >
				        <td colspan='2'>&nbsp; Product Offer</td>
                        <td align='right'>&nbsp;
                            <%If intOpenMode <> 1 Then %>
        						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
                            <%End If %>
                        </td>
                    </tr>
				    <tr >
					    <td style="white-space:nowrap" align='left'>&nbsp;<%=IIf(CommonFxn.User.UserPreferences.Item("SRView") = 0, "Search", "")%>
						    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
						    <%If Trim(strRefID) = "" Then %>
						        <input id="ButtMore" class="InputButtonBorder XXSmall" style="width: 90px;height: 20px" type="button" value="Adv Search" name="ButtMore" onclick="javascript:Criteria()" />
						    <%End if %>
					    </td>
                        <td style="white-space:nowrap" align='left'>&nbsp;
                            <%If CommonFxn.User.UserPreferences.Item("SRView") = 0 Then%>
                                <%=IIf(dtDtl.Rows.Count > 0, "Page ", "")%>&nbsp;
                                <input type="hidden" id="hdSelectedPage" name="hdSelectedPage" value='<%= intSelectedPage %>' />
                                <asp:label id="PageNo" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Green"></asp:label>&nbsp;
                                <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="<" name="btnPageBack" runat="server" />
                                <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value=">" name="btnPageNext" runat="server" />
                            <%End If%>&nbsp;&nbsp;
                        </td>
					    <td style="white-space:nowrap" align='right'>&nbsp;
				            <%If (intSRMode = 2) And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And Trim(strRefID) = "" Then%>
                                <input id='btnSaveTransfer' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Update' name='btnSaveTransfer' runat='server' />
				            <%End If %>
						    <%
						        If (intSRMode = 0) And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") And Trim(strRefID) = "" Then
						            Response.Write("<input id='btnPO' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='AddCatalog(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnPO'>&nbsp;")
						        End If
						        If (intSRMode = 0) And CommonFxn.GetOption("401036") Then
						            Response.Write("<input type='button' id='btnList' name='btnList' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' value='Listing' onclick='javascript:CallForm(" & Chr(34) & "LIST" & Chr(34) & ", " & Chr(34) & "401036000" & Chr(34) & ")' />&nbsp;")
						        End If
						    %>
					    </td>
				    </tr>
                </table>
				<%FillGrid%>
				<%If dtDtl.Rows.Count > 0 Then %>  
                    <table cellspacing='0' cellpadding='1' width='100%' border='0'>
                        <tr>
                            <td style="white-space:nowrap" align="left" class='questext2'>
                                &nbsp;<img alt="Open"  src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue) %>' />&nbsp;Open;&nbsp;
                                &nbsp;<img alt="Approved" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) %>' />&nbsp;Approved;&nbsp;
                                &nbsp;<img alt="Cancel" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) %>' />&nbsp;Cancel;&nbsp;
                                &nbsp;<img alt="Archieved" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue) %>' />&nbsp;Archieved&nbsp;

                                
                                <%If intSRMode <> 0 Then%>
                                    &nbsp;<img alt="Outstanding" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) %>' />&nbsp;Outstanding;&nbsp;
                                    &nbsp;<img alt="Overdue" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassRed)  %>' />&nbsp;Overdue;&nbsp;
                                    &nbsp;<img alt="Completed" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) %>' />&nbsp;Completed;&nbsp;
                                    &nbsp;<img alt="Delayed" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed) %>' />&nbsp;Delayed&nbsp;
                                    
                                <% End if %>
                            </td>
                            <td align='right' valign='top'>
                                <input id='btnRemove' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Remove' name='btnRemove' runat='server' />
                                &nbsp;
                            </td>
                        </tr>
                    </table>
			    <%End If %>
			    <!---------------------------------------------------------->
			    <input type='hidden' id='hdStyleID' name='hdStyleID' />
			    <input type='hidden' id='hdParam' name='hdParam' value='<%=strParamString%>' />
			    <input type='hidden' id='hdParamText' name='hdParamText' value='<%=strParamText%>' />
            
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
