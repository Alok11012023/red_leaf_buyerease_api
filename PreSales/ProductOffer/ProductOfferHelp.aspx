<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProductOfferHelp" CodeFile="ProductOfferHelp.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrProductOfferHelp" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-top:0;margin-left:0;margin-right:0;margin-bottom:0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
		function selectme(pRowID,param) 
			{
          
				if ('<%=strOptionID%>'=='301062000' || '<%=strOptionID%>'=='301008000')
                {
                   <% 
                   Dim strColorID As String
                   strColorID = ""
                   If(DataSet.Tables(0).Rows.count > 0) Then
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
                if ('<%=strOptionID%>'=='301062000' || '<%=strOptionID%>'=='301008000')
                {
                   if(window.opener != null)  window.opener.AddFromItem(jItemID+'|'+jColorID+'|'+'2');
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

        function Close()
            {
                window.close();
            }
        function pload()
            {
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
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr class="GroupHead" height='22'>
					<td align="left" colspan="2">&nbsp;Product Offer Help</td>
					<td align="right" colspan="3">
						<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:Close()" type="button" value="Exit" name="btnHome" />
					</td>
				</tr>
				<tr style="height : 28">
					<td noWrap>&nbsp;Status&nbsp;
						<asp:dropdownlist id="cboStatus" runat="server" Height="22" Width="100px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>
					</td>
					<td nowrap>Search:&nbsp;
						<input id="txtSearch" class='InputBorder' style="WIDTH: 100px" type="text" name="txtSearch" runat="server" /> 
						<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" class="InputButtonBorder XXSmall" runat="server"/>
					</td>
					<td noWrap align="left"><%=IIf(CboPage.Visible, "Page", "")%>
						<asp:dropdownlist id="CboPage" runat="server" Height="22" Font-Size="XX-Small" Width="201px"></asp:dropdownlist>&nbsp;
						<input id="BtnLookup" class="InputButtonBorder XXSmall" type="button" value="Go" name="BtnLookup" runat="server" /> 
						<input id="Btndecr" class="InputButtonBorder XXSmall" type="button" value="<" name="Btndecr" runat="server" /> 
						<input id="BtnIncr" class="InputButtonBorder XXSmall" type="button" value=">" name="BtnIncr" runat="server" />
					</td>
				</tr>
			</table>
			<%
				FillGrid()
			%>
			<input type="hidden" name='hdItemRowID' id='hdItemRowID'/>
		</form>
	</body>
</html>
