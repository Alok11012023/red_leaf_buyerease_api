<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.EDINav" CodeFile="EDINav.aspx.vb" %>

<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window"
    TagPrefix="cw1" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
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

    	function CallForm(jGenID,jRowID, jType, jType2, jType3)
			{
				switch (jGenID) {
            		case 'EDI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/EDI/POEDIEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"&Param=","_blank");
            				break;
            		case 'ESR':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/EDI/SREdiEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"&Param=","_blank");
            				break;
                    case 'ESRAD':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/EDI/SREDIEntryAdvance.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"&Param=","_blank");
            				break;	
            		case 'BPO':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID="+jRowID+"&Param=","_blank");
            				break;
            		case 'LIST':
			                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo="+jRowID+"&MoreCriteria="+jType+"&OptionID=<%=strOptionID%>&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=") ;
			                break;
                    case 'MRPEDI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/EDI/MRPEDITranx.aspx?OptionId=306092000&Mode=&pRowID="+jRowID+"&POItemRowID="+jType+"&MRPID="+jType2+"&Mode=1&Param=","_blank");
            				break;
                    case 'DSR':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/EDI/DSREDIEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"&Param=","_blank");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }
		function Criteria()
			{
			        <% if cboEDIType.SelectedValue ="PO" then %>
				        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=301069000&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=btnSearchGo") ;
					<% else if cboEDIType.SelectedValue ="SR" then%>
					    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=301069100&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=btnSearchGo") ;
                    <% else %>
                        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=301069200&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=btnSearchGo") ;
					<% end if%>
							        			        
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

    function SetcheckAll(objCheck)
        {
           onclick=SetArrayNValueByID('chkRemAdd','chk',objCheck,'hdCheckBoxCount',true)
        }

	function ConfirmAndProcess(fileName, fileID)
	{
	    var ToReProcess = confirm("Do you want to Process this file ");
	    if(ToReProcess==true)
	    {
	        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/EDI/ProcessData.aspx?FileLogID="+fileID+"&ProfileID=<%=cboProfile.SelectedValue%>","_blank","Toolbar=no, scrollbars, width=300, height=200");
                   
	    }
	
	}
	function CheckItemSelection(jConfirmMessage)
	//--------------------------------------------------------------------
		{
            var iCount =0;
            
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
	                alert('Select <%=cboEDIType.SelectedValue %>s first');
	                return false;
	            }
	            
	         //-------------------------------------------------------------------------------------
	        
			return ConfirmMessage(jConfirmMessage);
		}			
        function ShowEDIFileLog(){
                window.open("EDIFileLog.aspx?OptionID=<%=strOptionID%>&EDIType=<%=cboEDIType.SelectedValue%>&ProfileID=<%=cboProfile.SelectedValue%>");
            }
		function Home(){
				parent.location="<%=CommonFxn.GMainPage%>";
			}

		function UploadFile(){
			    if(!IsBlank(document.Form1.inpfileup.value))
			        document.Form1.btnUpload.click();
            }

        function UploadFile(){
			    if(!IsBlank(document.Form1.inpfileup.value))
			        document.Form1.btnUpload.click();
            }
        function EDI_ViewFile(jFileName){
			    if(confirm('This shall download the file.\n\nPlease Confirm?'))
                    window.open(jFileName);
            }
        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true">
    </asp:ScriptManager>
    <%
        Dim blnImport, blnProcess, blnMap As Boolean
        blnImport = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
        blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
        blnMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")

    %>
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td nowrap align="left" colspan="4">
                &nbsp;Electronic Data Interchange&nbsp;
            </td>
            <td nowrap align="right">
                <%If intOpenMode <> 1 Then%>
                <input type="button" id="btnbck" name="btnbck" value="Home" class="InputTopButton"
                    style="width: 60px; height: 22px" onclick="javascript:home()" />&nbsp;
                <%End If%>
            </td>
        </tr>
        <tr>
            <td valign='middle' nowrap width="2%">
                &nbsp;EDI Type:&nbsp;
                <asp:DropDownList ID="cboEDIType" AutoPostBack="True" runat="server" Font-Size="X-Small"
                    Font-Bold="true" Width="140px" Height="22">
                </asp:DropDownList>
                <%
                    If Not cboEDIType.Visible Then Response.Write("<span class='Bold'>" & cboEDIType.SelectedItem.Text & "</span>")
                %>
                &nbsp;
            </td>
            
            <td valign='middle' nowrap width="2%">
                &nbsp;Profile:&nbsp;
                <asp:DropDownList ID="cboProfile" AutoPostBack="True" runat="server" Font-Size="X-Small"
                    Font-Bold="true" Width="160px" Height="22">
                </asp:DropDownList>
                <%
                    If Not cboProfile.Visible Then Response.Write("<span class='Bold'>" & cboProfile.SelectedItem.Text & "</span>")
                %>
                &nbsp;
            </td>
            
            <td nowrap valign='middle'>
                &nbsp;Search&nbsp;
                <input id="txtSearch" class="InputText" type="text" style="width: 80px; height: 20px"
                    name="txtSearch" runat="server" />
                <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="Go" name="btnSearchGo" runat="server" />
                <%
                    If cboEDIType.SelectedValue <> "CO" Then
                        If cboEDIType.SelectedValue <> "MR" Then
                %>
                <input id="ButtMore" class="InputButtonBorder XXSmall" style="width: 80px; height: 20px"
                    type="button" value="Adv Search" name="ButtMore" onclick="javascript:Criteria()" />
                <%
                     End If
                End If
                %>
            </td>
            <td nowrap align='left'>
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
                    style='width: 0px; height: 0px; visibility: hidden;' />
            </td>
            <% 
                If cboEDIType.SelectedValue = "CO" OR  cboEDIType.SelectedValue = "MR" Then
                    If blnImport Then
                        Response.Write("<td noWrap align='left'>")
            %>
            <input id='inpfileup' type='file' runat='server' name='inpfileup' class='InputButtonBorder XXSmall'
                onchange='UploadFile()' style='width: 70px; height: 20px' />&nbsp;
            <%           
                Response.Write("</td>")
            End If
        Else
            Response.Write("<td noWrap align='right'>")
            If blnImport Then
                Response.Write("<input id='btnFileLog' class='InputButtonBorder XXSmall' style='width:100px;height: 20px' onclick='ShowEDIFileLog()' type='button' value='File Log' name='btnFileLog'>")
            End If
            Response.Write("&nbsp;")
            If CommonFxn.GetOption(strOptionID) AndAlso Not blnSR Then
                Response.Write("<input type='button' id='btnList' name='btnList' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-left:2px;' value='Listing' onclick='javascript:CallForm(" & Chr(34) & "LIST" & Chr(34) & ", " & Chr(34) & "301069000" & Chr(34) & ", " & Chr(34) & cboEDIType.SelectedValue & "|" & cboProfile.SelectedValue & "|" & strOptionID & Chr(34) & ")' style='margin-left: 4px' />")
            End If
                           
            Response.Write("</td>")
        End If
            %>
        </tr>
    </table>
    <%FillGrid()%>
    <table cellspacing='0' cellpadding='1' width='100%' border='0'>
        <tr>
            <td align='left' valign='top'>
                <%  If blnSR_Spiral Then%>
                &nbsp;<input id='btnAutoMap' name='btnAutoMap' class='InputButtonBorder XXSmall'
                    style='width: 60px; height: 20px;' type='submit' value='Auto Map' runat='server' />
                &nbsp;<input id='btnAutoProcess' name='btnAutoProcess' class='InputButtonBorder XXSmall'
                    style='width: 80px; height: 20px;' type='submit' value='Auto Process' runat='server' />
                <%End If%>
            </td>
            <td align='right' valign='top'>
                <input id='btnMap' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px'
                    type='submit' value='Map' name='btnMap' runat='server' />
                <input id='btnProcess' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px'
                    type='submit' value='Process' name='btnProcess' runat='server' />
                <input id='btnSkip' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px'
                    type='submit' value='Skip' name='btnSkip' runat='server' />
                <input id='btnRework' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px'
                    type='submit' value='Rework' name='btnRework' runat='server' />
                <input id='btnRemove' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px'
                    type='submit' value='Remove' name='btnRemove' runat='server' />
                &nbsp;
            </td>
        </tr>
        <tr>
            <td nowrap align="left" colspan='2'>
                &nbsp;
                <% If cboEDIType.SelectedValue <> "CO" Then%>
                &nbsp;<img alt="Not Mapped" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus) %>' />&nbsp;<span
                    class='questions'>Not Mapped;</span>&nbsp; &nbsp;<img alt="Mapped" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourGlass) %>' />&nbsp;<span
                        class='questions'>Mapped;</span>&nbsp; &nbsp;<img alt="Skip" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossGrey) %>' />&nbsp;<span
                            class='questions'>Skip;</span>&nbsp; &nbsp;<img alt="Processed" src='<%= FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) %>' />&nbsp;<span
                                class='questions'>Processed</span>&nbsp;
                <% End If%>
            </td>
        </tr>
    </table>
    <!---------------------------------------------------------->
    <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
        ForeColor="Red"></asp:Label>&nbsp;
    <input id='btnUpload' style='width: 0px; height: 0px; visibility: hidden' type='submit'
        value='Upload' name='btnUpload' runat='server' />
    <input type='hidden' id='hdDtlID' name='hdDtlID' />
    <input type='text' id='hdDtl' name='hdDtl' style='width: 0px; height: 0px' />
    <input type='hidden' id='hdStyleID' name='hdStyleID' />
    <input type='hidden' id='hdParam' name='hdParam' value='<%=strParamString%>' />
    <input type='hidden' id='hdParamText' name='hdParamText' value='<%=strParamText%>' />
    <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
    <input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />

    <!-- ----------------------------------------------------------------------- -->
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
        <input id='btnRefresh' class='InputButtonBorder XXSmall' style='width: 0px; height: 0px'
                    type='button' value='Remove' name='btnRefresh' runat='server' />
                      <input type="hidden" name="hddEDIType" id="hddEDIType" />
                        <input type="hidden" name="hddProfileID" id="hddProfileID" />
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
