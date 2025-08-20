<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SampleRequestItemHelp" CodeFile="SampleRequestItemHelp.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">

    <head id="hdrSampleRequestItemHelp" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
     <div id="Div1" runat="server">
		<script type="text/javascript" language="javascript">

		function selectme(pRowID,param) 
			{
                if ('<%=strOptionID%>'=='301062000' || '<%=strOptionID%>'=='301008000' || '<%=strOptionID%>'=='302031000')
                {
                   <% 
                   Dim strColorID As String
                   strColorID = ""
                   If(DataSet.Tables(0).Rows.count>0) Then
                       strColorID = Trim(DataSet.Tables(0).Rows(0)("ColorID"))
                   End If
                    response.write("ProceedWithPO(pRowID,'" & strColorID &" ');" & vbnewline)
                    response.write("return true;")
                   %>
                }
                else
                {
				    <%
					    response.write("if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & " != null)" & vbnewline)
					    response.write("{" & vbnewline)
					    response.write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=strTrans(param,'_',' ');" & vbnewline)
					    response.write("window.opener.document.Form1." & HelpIdfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=pRowID;" & vbnewline)
					    response.write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".focus();" & vbnewline)
					    response.write("}" & vbnewline)
				    %>
                }
				window.close();
			}
		
			function ProceedWithPO(jItemID, jColorID)
			{
                var strMsg='';
                var enable;
                //strMsg = POItemAddEntry.CheckIfItemExistinPO('<%=strOptionID%>','<%=strPOID%>', document.Form1.hdItemID.value, document.Form1.hdColorID.value).value;
                if(!IsBlank(strMsg) && !confirm(strMsg)) return false;
                if (document.Form1.chkEnable != null)
                    {
                    enable = document.Form1.chkEnable.checked ? 1 : 0
                    }
                if ('<%=strOptionID%>'=='301062000' || '<%=strOptionID%>'=='301008000' || '<%=strOptionID%>'=='302031000')
                {
                   if(window.opener != null)  window.opener.AddFromItem(jItemID+'|'+jColorID+'|'+'1');
                   window.close();
                }
			}

    //	function callform(jCallFrom,fabtype,prodId, pRowID)
    //		{
    //			var winObj;
    //			if (fabtype==0)
    //				winObj = window.open("ItemMasterEntry.aspx?OptionID=<%=strOptionID%>&RowID=" + pRowID + "&Mode=" + ((jCallFrom>1) ? 0 : 1) + "&ProdID="+prodId+"&FabSpecID=" + ((jCallFrom>1) ? 0 : jCallFrom ) + "");
    //			else
    //				winObj = window.open("ItemSetMasterEntry.aspx?OptionID=<%=strOptionID%>&RowID=" + pRowID + "&Mode=" + ((jCallFrom>1) ? 0 : 1) + "&ProdID="+prodId+"&FabSpecID=" + ((jCallFrom>1) ? 0 : jCallFrom ) + "");	
    //			winObj.focus();
    //		}
    		
    //	function callBack()
    //	{
    //			var f=document.Form1;	
    //			var strState="<%=strFrmState%>";
    //			var arrState2=strState.split("~");
    //			var arrState=arrState2[0].split("|");
    //			strState = "";
    //			for(i=0;i<arrState.length;i++)
    //			{
    //				if(i==4)
    //				{
    //					strState +=f.cboSearch.value +"|";
    //				}
    //				else if(i==5)
    //				{
    //					strState +=f.txtsearch.value +"|";
    //				}
    //				else
    //				{
    //					strState += arrState[i] +"|";
    //				}
    //			}
    //			strState += "~"; 
    //			parent.location="MadeupSelection.aspx?OptionID=<%=strOptionID%>&ProdID=<%=strStatusID%>&frmstate=" + strState+"&Type=<%=intType%>";
    //		}

        function pload()
            {
                InitJS('SampleRequestItemHelp', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
            	<%
			        If intCloseMe = 1 Then
			            Response.Write("ProceedWithPO('" & strItemID & "', '" & strColorID & "');" & vbNewLine)
			            Response.Write("return;" & vbNewLine)
			        End If
			    %>

            }
		</script>
        </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
               <%  FrontObject.GetPageHeader("SampleRequestItemHelp", False, False, 2, 1, "&nbsp;Sample Request", "<input type='button' id='btnHome' name='btnHome' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:CloseME() />&nbsp;")%>
				

				<tr style="height:28">
					<td noWrap>&nbsp;Status&nbsp;
						<asp:dropdownlist id="cboStatus" runat="server" Height="22" Width="100px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>
					</td>
					<td nowrap>Search:&nbsp;
						<input id="txtSearch" class='InputBorder' style="WIDTH: 100px" type="text" name="txtSearch" runat="server" /> 
						<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" class="InputButtonBorder XXSmall" runat="server"/>
					</td>
					<td noWrap align="right">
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
				</tr>
			</table>
			<%
				FillGrid()
			%>
            <br /> <br /> <br /> <br />
              <%  FrontObject.GetPageFooter("VPOENTRY", False, True, 5, 1, "", "")%>
			<input type="hidden" id='hdItemRowID' name='hdItemRowID'/>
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
