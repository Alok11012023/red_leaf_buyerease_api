<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SmplNavV2" CodeFile="SmplNavV2.aspx.vb" %>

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
<body onload="pload()" style="margin-bottom: 0; margin-left: 0px; margin-right: 0px;
    margin-top: 0px">
    <div runat="server">
        <script type="text/javascript" language="javascript">
    // ==== Hierarchial ===============================================
    // ================================================================
    // ==== Transfer Teams ============================================
        function CheckRelation(jIdx)
            {
                var strTeamString = '000000';
                strTeamString = SmplNavV2.CheckTeamRelation(document.Form1.hdTeamID1[jIdx].value, document.Form1.hdMRTeamID1[jIdx].value, document.Form1.hdLRTeamID1[jIdx].value, document.Form1.hdQRTeamID1[jIdx].value, document.Form1.hdQPATeamID1[jIdx].value, document.Form1.hdCustomerID[jIdx].value, document.Form1.hdVendorID[jIdx].value, document.Form1.hdDesignerID1[jIdx].value).value;
                document.Form1.txtMRTeamDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(0,1)) == 0) ? "" : "red");
                document.Form1.txtLRTeamDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(1,1)) == 0) ? "" : "red");
                document.Form1.txtQRTeamDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(2,1)) == 0) ? "" : "red");
                document.Form1.txtQPATeamDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(3,1)) == 0) ? "" : "red");
                document.Form1.txtCustomerDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(4,1)) == 0) ? "" : "red");
                document.Form1.txtVendorDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(5,1)) == 0) ? "" : "red");
                document.Form1.txtDesignerDescr[jIdx].style.color = ( ( getInteger(strTeamString.substr(6,1)) == 0) ? "" : "red");
            }

        function SetALLTeamDescr()
            {
                var i, jID='', arr, blnDirty = false;
                if( IsBlank(document.Form1.txtTeamDescr1[0].value) ) return;
                
                jID = document.Form1.hdTeamID1[0].value;
                document.Form1.hdTeamID1[0].value = '';
                document.Form1.txtTeamDescr1[0].value = '';
                
                arr = jID.split('|');
                if(arr.length < 3) return;

                for(i=1; i < GetValueByID('txtTeamDescr1').length; i++)
                    {
                        if( getInteger(document.Form1.hdPOTeamMode[i].value) != 0 ) continue;

                        blnDirty = (document.Form1.hdTeamID1[i].value != arr[0]);

                        document.Form1.hdTeamID1[i].value = arr[0];
                        document.Form1.txtTeamDescr[i].value = arr[1];
                        document.Form1.txtCoordinator[i].value = arr[2];
                        document.Form1.txtTeamDescr[i].style.fontWeight = ( (document.Form1.hdTeamID[i].value == arr[0]) ? "normal" : "Bold");

                        if(blnDirty) CheckRelation(i);
                    }
            }
            
        function SetALLSubTeamDescr(txtOld, txtNew, hdOld, hdNew)
            {
                if(txtNew == null) return;
                if( IsBlank(txtNew[0].value) ) return;

                var i, blnDirty = false;

                for(i=1; i < txtNew.length; i++)
                    {
                        if( getInteger(document.Form1.hdPOTeamMode[i].value) != 0 ) continue;
                        blnDirty = (hdNew[i].value != hdNew[0].value);
                        txtOld[i].value = txtNew[0].value;
                        hdNew[i].value = hdNew[0].value;
                        txtOld[i].style.fontWeight = ( (hdNew[i].value == hdOld[i].value) ? "normal" : "bold");

                        if(blnDirty) CheckRelation(i);
                    }

                txtNew[0].value = '';
                hdNew[0].value = '';
            }
            
        function SetTeamDescr(jIdx)
            {
                var jID='', arr, blnDirty = false;
                if( IsBlank(document.Form1.txtTeamDescr1[jIdx].value) ) return;
                document.Form1.txtTeamDescr1[jIdx].value = '';
                
                jID = document.Form1.hdTeamID1[jIdx].value;
                arr = jID.split('|');
                if(arr.length < 3) return;

                if(document.Form1.hdTeamID1[jIdx].value != arr[0]) blnDirty = true;
                document.Form1.hdTeamID1[jIdx].value = arr[0];
                document.Form1.txtTeamDescr[jIdx].value = arr[1];
                document.Form1.txtCoordinator[jIdx].value = arr[2];
                document.Form1.txtTeamDescr[jIdx].style.fontWeight = ( (document.Form1.hdTeamID[jIdx].value == arr[0]) ? "normal" : "Bold");
                
                if(blnDirty) CheckRelation(jIdx);
            }
            
        function SetSubTeamDescr(txtOld, txtNew, hdOld, hdNew, jIdx)
            {
                var blnDirty = false;
                if(txtOld == null) return;

                if( IsBlank(txtNew[jIdx].value) ) return;
                
                if(txtOld[jIdx].value != txtNew[jIdx].value) blnDirty = true;
                
                txtOld[jIdx].value = txtNew[jIdx].value;
                txtNew[jIdx].value = '';
                txtOld[jIdx].style.fontWeight = ( (hdNew[jIdx].value == hdOld[jIdx].value) ? "normal" : "bold");

                if(blnDirty) CheckRelation(jIdx);
            }            
            
		function OpenHelp(HelpNo, txtText, txtID, jIdx)
		    {
		        if(txtText.length != null) 
		            {
		                txtText += '[' + jIdx +']';
		                txtID += '[' + jIdx +']';
		            }
			        window.open("../helps/HelpForm.aspx?HelpNo="+HelpNo+"&IdField="+txtID+"&TextField="+txtText+"&TextAlso=T","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
//                    jsOpenHelp(HelpNo, txtText, txtID)
		    }

    // ================================================================
    	function CallForm(jGenID,jRowID, jType)
			{
             var sURL = '', sParam = '';

				switch (jGenID) {
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VEN' :     // Vendor
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType="+jType+"&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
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
            		case 'SRE':
                            //jsCallMasterForm("SRE",jRowID,'','','','','');
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"&Param=");
            				break;	           	
                    case 'HIS':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplNavV2.aspx?OptionID=<%=strOptionID%>&mode=&RefID="+jRowID+"&DtlID=&ItemID=");
            				break;	    				
            		case 'SPEC':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplTechSpec.aspx?OptionID=<%=strOptionID%>&mode=&SRID="+jRowID+"&TemplateTypeID="+jType+"");
            				break;			            				
            		case 'CAL':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SamplingTnA.aspx?OptionID=<%=strOptionID%>&pRowID="+jRowID+"");
            				break;
            		case 'COM':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType=61&ContextString="+jType+"&Mode=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				break;
            		case 'ENCL':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType=61&ContextString="+jType+"&Mode=<%=intMode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				break;
            		case 'LIST':
			                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=016&OptionID="+jRowID+"&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=") ;
			                //window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtToHtml.aspx?ParamInfo=016&OptionID=<%=strOptionID%>&setDefValue=<%=strParamString%>&SetText=<%=strParamText%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=") ;
			                break;
			        case 'WEBLINK':
                          	window.open(jRowID);
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }
        function AddActivity(jNo)
		    { 
			    //window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Po/POActivitypicker.aspx?OptionID=<%=strOptionID%>&RepID="+jNo+"");  //,"_blank","toolbars=no, status=yes, scrollbars=yes");
                OpenFormParamEx(jRootPath + "/" + "Po/POActivitypicker.aspx", "OptionID=<%=strOptionID%>&RepID="+jNo, "_blank",'','');
		    }	
		
		function AddPO(jMode,pRowID)
			{
				//window.open("SmplAddEntry.aspx?OptionID=<%=strOptionID%>&Mode="+jMode+"&pRowID="+pRowID+"&ItemID=<%=strItemID%>");
                OpenFormParamEx("SmplAddEntry.aspx", "OptionID=<%=strOptionID%>&Mode="+jMode+"&pRowID="+pRowID+"&ItemID=<%=strItemID%>", "_blank",'','');
			}
//		function Sample()
//			{
//				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/Sample/Sample.aspx?OptionID=<%=strOptionID%>&Paraminfo=<%=strParamString%>");
//			}
		function TransferPO()
			{
				window.location="SmplNavV2.aspx?OptionID=301006000&SRMode=2&OpenMode=1";
				//window.open("SRTransfer.aspx?OptionID=301006000&SRMode=2&OpenMode=1");
			}

//  	function checkAll(objCheck, Value2Set)
//		{
//			var I;		
//			if (objCheck.length == undefined)
//					objCheck.checked = Value2Set;
//			else					
//				for (I=0; I < objCheck.length; I++)
//					objCheck(I).checked = Value2Set;
//		}
		
//	function CheckSRSelection(jConfirmMessage)
//		{
//		    var i, chkCount=0;
//		    if (GetValueByID('chkRemove') == null) return false;
//			if (GetValueByID('chkRemove').length == null)
//				    {
//					    if (GetValueByID('chkRemove').checked) chkCount += 1;
//				    }
//				else
//				    {
//			            for (i=0;i< GetValueByID('chkRemove').length;i++)
//				            {				
//					            if (document.Form1.chkRemove[i].checked) chkCount += 1;
//				            }	
//				    }
//	        if(chkCount < 1) 
//	            {
//	                alert('Select Sample Requests first');
//	                return false;
//	            }
//			return ConfirmMessage(jConfirmMessage);
//		}			

        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager ID="smRuleList" runat="server">
    </asp:ScriptManager>
    <table cellspacing='0' cellpadding='0' width='100%' border='0'>
        <tr class="GroupHead" height='24'>
            <td colspan='2'>
                &nbsp;<%=CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " " & IIf(Trim(strRefID) = "", "Tracking", "History") & IIf(intSRMode = 2, " - Responsibility Transfer", "")%>
            </td>
            <td align='right'>
                &nbsp;
                <%If intOpenMode <> 1 Then%>
                <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton"
                    style="width: 60px; height: 20px" onclick="javascript:CloseME()" />&nbsp;
                <%End If%>
            </td>
        </tr>
        <tr style="height: 24">
            <td nowrap align='left'>
                &nbsp;<%=IIf(CommonFxn.User.UserPreferences.Item("SRView") = 0, "Search", "")%>
                <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
                <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px; height: 20px"
                    type="button" value="Go" name="btnSearchGo" runat="server" />
                <%
                    If Trim(strRefID) = "" Then
                        sValue = "jsOpenReport(" & Chr(34) & "010" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", -1, 0, 0, 0, " _
                            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                            & Chr(34) & "hdParam" & Chr(34) & ", " & Chr(34) & "hdParamText" & Chr(34) & ", " & Chr(34) & btnSearchGo.ClientID & Chr(34) & ")"
                        Response.Write("<input id='btnAdvSearch' class='InputButtonBorder XXSmall' style='width: 80px;height: 20px' type='button' " _
                            & " value='Adv Search' name='btnAdvSearch' onclick='javascript:" & sValue & "' />")
                    End If
                %>
                <input id="btnRefresh" name="btnRefresh" class="InputNoButtonBorder" style="width: 0px;
                    height: 0px; visibility: hidden;" type="submit" value="" />
            </td>
            <td nowrap align='left'>
                &nbsp;
                <%
                    If CommonFxn.User.UserPreferences.Item("SRView") = 0 Then
                        Response.Write("<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
                        Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
                        If intTotalPages > 1 And intSelectedPage > 0 Then
                            Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                        End If
                        If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                            Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
                        End If
                        Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
                        Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
                    End If
                %>
                <input type='submit' runat='server' id='btnPageReload' name='btnPageReload' value='Refresh'
                    style='width: 0px; height: 0px; visibility: hidden' />
                <input type='submit' runat='server' id='btnBulkUpdate' name='btnBulkUpdate' value='' style='width: 0px;height: 0px; visibility:hidden' />
                &nbsp;
            </td>
            <td nowrap align='right'>
                &nbsp;
                <%If (intSRMode = 2) And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And Trim(strRefID) = "" Then%>
                <input id='btnSaveTransfer' class='InputButtonBorder XXSmall' style='width: 60px;
                    height: 20px' type='submit' value='Update' name='btnSaveTransfer' runat='server' />
                <%End If%>
                <%
                    If (intSRMode = 0) And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") And Trim(strRefID) = "" Then
                        Response.Write("<input id='btnPO' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='AddPO(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnPO'>&nbsp;")
                    End If
                    If (intSRMode = 0) And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And Trim(strRefID) = "" And CommonFxn.User.UserPreferences.Item("SRView") = 0 Then
                        Response.Write("<input id='btnTransferSR' class='InputButtonBorder XXSmall' style='width:60px;height: 20px' onclick='TransferPO()' type='button' value='Transfer' name='btnTransferSR'>&nbsp;")
                    End If
                    If (intSRMode = 0) And CommonFxn.GetOption("401036") Then
                        sValue = "jsOpenReport(" & Chr(34) & "016" & Chr(34) & ", " & Chr(34) & "401036000" & Chr(34) & ", 0, 0, 0, 0, " _
                            & Chr(34) & FrontObject.FixURL(Trim(strParamString), False) & Chr(34) & ", " _
                            & Chr(34) & FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ")"
                        Response.Write("<input type='button' id='btnList' name='btnList' value='Listing' onclick='javascript:" & sValue & "' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />&nbsp;")
                    End If
                %>
                <!--<input id="btnView" class="InputButtonBorder XXSmall" style="width: 80px;height: 20px" type="button" value="Hierarchial" name="btnView" onclick="javascript:Sample()" />!-->
                <input type='button' id='btnView' name='btnView' value='Hierarchial' class='InputButtonBorder XXSmall'
                    style='width: 72px; height: 20px' runat="server" />
            </td>
        </tr>
    </table>
    <%FillGrid()%>

    <input type="hidden" name="hdBulkActionType" id="hdBulkActionType" />
	<input type="hidden" name="hdBulkActionParameter" id="hdBulkActionParameter" />

    <%If dtDtl.Rows.Count > 0 Then%>
    <table cellspacing='0' cellpadding='1' width='100%' border='0'>
        <% If lblErrorMsg.Visible Then%>
        <tr>
            <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
        </tr>
        <%End If%>
        <%If CommonFxn.User.UserPreferences.Item("SRView") = 0 Then%>
        <tr>
            <td nowrap align="left" class='questext2'>
                <%
                    Response.Write("&nbsp;<img alt='Open' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue) & "' />&nbsp;Open;&nbsp;")
                    Response.Write("&nbsp;<img alt='Approved' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Ready) & "' />&nbsp;Approved;&nbsp;")
                    Response.Write("&nbsp;<img alt='Cancel' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;Cancel;&nbsp;")
                    Response.Write("&nbsp;<img alt='Archieved' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue) & "' />&nbsp;Archieved;&nbsp;")

                    Response.Write("&nbsp;&nbsp;&nbsp;<img  alt='No Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />No Comments&nbsp;")
                    Response.Write("&nbsp;<img  alt='Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon) & "' />Comments&nbsp;")
                    Response.Write("&nbsp;<img alt='Comments Unread' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />Comments Unread&nbsp;")
                            
                    If intSRMode = 0 Then
                        Response.Write("&nbsp;&nbsp;&nbsp;")
                        Response.Write("&nbsp;<img alt='Outstanding' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />&nbsp;Outstanding;&nbsp;")
                        Response.Write("&nbsp;<img alt='Overdue' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassRed) & "' />&nbsp;<span class='ErrorMessage Bold'>Overdue;</span>&nbsp;")
                        Response.Write("&nbsp;<img alt='Completed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Completed;&nbsp;")
                        Response.Write("&nbsp;<img alt='Delayed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed) & "' />&nbsp;<span class='ErrorMessage'>Delayed</span>&nbsp;")
                    End If%>
            </td>
          <%--  <td nowrap align='right' valign='top'>
                <input id='btnRemove' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px'
                    type='submit' value='Remove' name='btnRemove' runat='server' />
                &nbsp;                
            </td>--%>
            <td nowrap align='right' valign='top'>
                <%
                    Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                        & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow = 0 And IsApplicable > 0").Length > 0, "", "hidden") & "' " _
                        & " href='javascript:RestoreFormContent()' class='questext2 XXSmall'>Restore Hidden Components</a>")
                    Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                    Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                %>
            </td>
        </tr>
        <%End If%>
    </table>
    <%End If%>
    <!---------------------------------------------------------->
    <%
        Response.Write("<input type='hidden' id='hdParam' name='hdParam' value='" & FrontObject.FixURL(Trim(strParamString)) & "' />")
        Response.Write("<input type='hidden' id='hdParamText' name='hdParamText' value='" & FrontObject.FixURL(Trim(strParamText)) & "' />")
    %>
    <input type='hidden' id='hdStyleID' name='hdStyleID' />
    <input type='hidden' id='hdSRID' name='hdSRID' value='' />
    <input type='button' id='btnShowSREntry' name='btnShowSREntry' onclick='javascript:Open_SREntry()'
        value='' style='width: 0px; height: 0px; visibility: hidden' />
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
