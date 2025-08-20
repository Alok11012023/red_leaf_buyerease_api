<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.QRPlan" CodeFile="QRPlan.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrQRPlan" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
</head>
	<body onload="pload()" leftmargin="0" rightmargin="0" topmargin="0">
    <div runat="server">
    <script language="javascript">
           
    	function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VEN' :     // Vendor
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEM' :     // Team
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'LR' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	
                   case 'ITEM' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'SET':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnATranx.aspx?OptionID=301016000&POItemRowID="+jRowID+"");
            				break;
            		case 'CAL':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID=301016000&POItemRowID="+jRowID+"");
            				break;
            		case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=" + jRowID + "","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'BPO':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'POI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID=301015000&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
            				break;	           	
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }
        function AddActivity()
		    { 
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Po/POActivitypicker.aspx?OptionID=<%=strOptionID%>&RepID=045","_blank","toolbars=no, status=yes, scrollbars=yes");
		    }	
		
		function AddInspection(jMode,pRowID)
			{
				//window.open("InspectionEntry.aspx?OptionID=<%=strOptionID%>&intmode="+jMode+"&pRowID="+pRowID+"");
				//window.open("InspectionEntry.aspx?OptionID=<%=strOptionID%>&intmode="+jMode);
				window.open("../QRInspection/FeedbackList.aspx?OptionID=<%=strOptionID %> &RowID=&mode=<%=intMode%>")
			}

		function Criteria()
			{
				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=009&setDefValue=<%=strParamString%>&SetText=<%=strParamText%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=btnSearchGo") ;
			}

		function Home()
			{
				parent.location="<%=CommonFxn.GMainPage%>";
			}
  	function checkAll(objCheck, Value2Set)
		{
			var I ;		
			if (objCheck.length == undefined)
					objCheck.checked = Value2Set;
			else					
				for (I=0; I < objCheck.length; I++)
					objCheck(I).checked = Value2Set;
		}
		function removechk()
		{
			if (document.Form1.chkRemAdd.length == undefined)
				{
					if (document.Form1.chkRemAdd.checked) 
							return true;
				}

			var I ;		
			for (I=0;I<document.Form1.chkRemAdd.length;I++)
				{				
					if (document.Form1.chkRemAdd(I).checked) 
							return true;							
				}	
			return false;
		}			
		function CallSubmit()
			{
				var intcnt = 0;
				if(tblDetail.records==1)
					intcnt = ((document.Form1.chkPORemove.checked) ? 1 : 0 );
				else
					{
					for(i=1;i<=tblDetail.records;i++)
						{
							if(document.Form1.chkPORemove[i].checked)
								intcnt = 1;
								break;			
						}
					}
				if(intcnt > 0) return true;
				else
				    {
				        alert("Please select POs that you wish to delete!");
					    return false;
					}
			}
		function pload()
			{
             InitJS('QRPlan', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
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
				Dim blnAdd, blnEdit as boolean
			   
				blnAdd = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "001")
				blnEdit = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "011")
			%>
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
					    <td colspan='4'>&nbsp;Quality Inspection</td>
				    </tr>
				    <tr style="height:24">
					    <td noWrap align='left'>
						    &nbsp;Search
						    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
						    <input id="ButtMore" class="InputButtonBorder XXSmall" style="width: 70px;height: 20px" type="button" value="Adv Search" name="ButtMore" onclick="javascript:Criteria()" />
					    </td>
					    <td noWrap align='left'>&nbsp;
						    <%if cboPage.Items.Count > 1 then %>
							    Page No.&nbsp;
							    <asp:dropdownlist id="cboPage" runat="server" Height="22" Width="139px" Font-Size="XX-Small"></asp:dropdownlist>
							    <input id="btnPageGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnPageGo" runat="server" />
							    <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="<" name="btnPageBack" runat="server" />
							    <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value=">" name="btnPageNext" runat="server" />
							    &nbsp;&nbsp;
						    <%end if%>
					    </td>
					    <td noWrap align='right'>
						    <%
						       ' If blnAdd And intQRMode = 0 Then
						            Response.Write("<input id='btnPO' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='AddInspection(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnPO'>&nbsp;")
						      '  End If
						    %>	
					    </td>
				    </tr>
				  </table>
				  <%FillGrid%>
                  <table cellspacing='0' cellpadding='1' width='100%' border='0'>
                        <tr>
                            <td nowrap align="left" class='questext2'>
                                <%
                                    Response.Write("&nbsp;<img alt='Open' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue) & "' />&nbsp;Open;&nbsp;")
                                    Response.Write("&nbsp;<img alt='Cancel'  src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;Cancel;&nbsp;")
                                    Response.Write("&nbsp;<img alt='Closed'  src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue) & "' />&nbsp;Closed;&nbsp;")
                                    If intQRMode = 1 Then
                                        Response.Write("&nbsp;&nbsp;&nbsp;")
                                        Response.Write("&nbsp;<img alt='Outstanding' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />&nbsp;Outstanding;&nbsp;")
                                        Response.Write("&nbsp;<img alt='Overdue' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassRed) & "' />&nbsp;Overdue;&nbsp;")
                                        Response.Write("&nbsp;<img alt='Completed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Completed;&nbsp;")
                                        Response.Write("&nbsp;<img alt='Delayed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed) & "' />&nbsp;Delayed&nbsp;")
                                    End If

                                %>
				            </td>
                            <td align='right' valign='top'>
                                <input id='btnCancel' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Cancel' name='btnCancel' runat='server' />
                                <input id='btnClose' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Close' name='btnClose' runat='server' />
                                <input id='btnRework' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Rework' name='btnRework' runat='server' />
                                <input id='btnRemove' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Remove' name='btnRemove' runat='server' />
                                &nbsp;
                            </td>
                    </tr>
                 </table>
				  
			    <!---------------------------------------------------------->
			    <input type='hidden' id = 'hdDtlID'  name='hdDtlID'/>
			    <input type='text' name = 'hdDtl' id = 'hdDtl' style='WIDTH: 0px; HEIGHT: 0px'/>
			    <input type='hidden' id = 'hdStyleID' name='hdStyleID' />
			    <input type='hidden' id = 'hdParam' name='hdParam' value='<%=strParamString%>' />
			    <input type='hidden' id = 'hdParamText' name='hdParamText' value='<%=strParamText%>' />
                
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
