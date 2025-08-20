<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.CampaignNav" CodeFile="CampaignNav.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCampaignNav" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-left:0; margin-right:0; margin-top:0; margin-bottom:0">
    <div id="Div1" runat="server">
        <script type="text/javascript" language="javascript">

	    function checkAll(objCheck, Value2Set)
		{
			var I ;		
			if (objCheck.length == undefined)
					objCheck.checked = Value2Set;
			else					
				for (I=0; I < objCheck.length; I++)
					objCheck(I).checked = Value2Set;
		}
		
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
	                alert('Select POs first');
	                return false;
	            }
			return ConfirmMessage(jConfirmMessage);
		}			

    // ================================================================
    	function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
            		case 'CAMPAIGNNAV':
    		               window.location = "CampaignNav.aspx?OptionID=<%=strOptionID%>&CampaignMode="+jType+"&OpenMode=1";
            				break;
            		case 'CAMPAIGNENTRY':
            		        switch (getNumeric(jType)) {
            		            case 1:                 // Mailing List
                		                window.open("MailingListEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&intMode=0");
            		                    break
            		            case 2:                 // Sent Campaigns
                		                window.open("SendCampaignEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"&intMode=0");
            		                    break
            		            default:                // Mail Campaigns
                		                window.open("CampaignEntry.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"");
            		                    break
            		            }
            				break;
            		case 'CAMPAIGNVIEW':
                            window.open("CampaignPreview.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"");
            				break;
		           	
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }
		
	    function back()
		    {
			    window.close();
		    }
		function pload()
			{
                InitJS('CampaignNav', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');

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
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
					    <td colspan='3'>
					        &nbsp;<%=IIf(intCampaignMode = 2, "Campaign Logs", IIf(intCampaignMode = 1, "Mailing List", "Mail Campaigns"))%>&nbsp;
					    </td>
					    <td align="right">
                            <%If intOpenMode <> 1 Then%>
                                <input id="btnbck" class="InputTopButton" style="width: 46px; height: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnbck" />
                            <%End If%>
					    &nbsp;</td>
				    </tr>
				    <tr style="height:24">
					    <td noWrap align='left'>
						    &nbsp;Search
						    <input id="txtSearch" class="InputText" type="text" style="width: 180px; height: 20px" name="txtSearch" runat="server" />
						    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
					    </td>
					    <td noWrap align='left'>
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
                        <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh' style='width: 0px;height: 0px; visibility:hidden' />
					    &nbsp; 
					    </td>
					    <td noWrap colspan='2' align='right'>
						    <%
						        If blnThisView Then
						            Response.Write("<input type='button' id='btnAdd' name='btnAdd' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-left:2px;' value='Add' onclick='javascript:CallForm(" & Chr(34) & "CAMPAIGNENTRY" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & intCampaignMode & Chr(34) & ")' />")
						        End If
						        If blnCampaign And intCampaignMode <> 0 And intOpenMode = 1 Then
						            Response.Write("<input type='button' id='btnCampaignList' name='btnCampaignList' class='InputButtonBorder XXSmall' style='WIDTH: 100px; HEIGHT: 20px; margin-left:2px;' value='Campaigns' onclick='javascript:CallForm(" & Chr(34) & "CAMPAIGNNAV" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "0" & Chr(34) & ")' />")
						        End If
						        If blnMailingList And intCampaignMode <> 1 And intOpenMode = 1 Then
						            Response.Write("<input type='button' id='btnMailingList' name='btnMailingList' class='InputButtonBorder XXSmall' style='WIDTH: 100px; HEIGHT: 20px; margin-left:2px;' value='Mailing List' onclick='javascript:CallForm(" & Chr(34) & "CAMPAIGNNAV" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")' />")
						        End If
						        If blnCampaignLog And intCampaignMode <> 2 And intOpenMode = 1 Then
						            Response.Write("<input type='button' id='btnCampaignLog' name='btnCampaignLog' class='InputButtonBorder XXSmall' style='WIDTH: 100px; HEIGHT: 20px; margin-left:2px;' value='Send Mail' onclick='javascript:CallForm(" & Chr(34) & "CAMPAIGNNAV" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "2" & Chr(34) & ")' />")
						        End If
						    %>
					    &nbsp;</td>
				    </tr>
				  </table>
				  <%FillGrid%>

            <table cellspacing='0' cellpadding='1' width='100%' border='0'>
                <tr>
                    <td align='right' valign='top'>
                        <input id='btnRemove' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Remove' name='btnRemove' runat='server' />
                        &nbsp;
                    </td>
                </tr>
            </table>
				  
            <input type='hidden' id='hdCampaignID' name='hdCampaignID' />
            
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
