<%@ Page Language="VB" AutoEventWireup="false" CodeFile="ReceiptNav.aspx.vb" Inherits="BuyerEaseBH.ReceiptNav" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrReceiptNav" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <title>Commission List</title>
		<link  id="cssLink" runat ="server" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-bottom:0;margin-left:0;margin-right:0;margin-top:0;">
    <div runat ="server" >
    <script language="javascript">

    	function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
				   
            		case 'CLM' :    
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Receipt/ReceiptEntry.aspx?OptionId=<%=strOptionID%>&pRowID="+jRowID+"&Mode=2&Param=","_blank","toolbar=no, status=yes, scrollbars");
                			break;
			           }
				return;
    	    }
    	   // Pradip         19-Jul-2008     Entry Form To open Commission Entry Form //
		   function AddReceipt(jMode,pRowID)
			{
				window.open("ReceiptEntry.aspx?OptionID=<%=trim(Mid(strOptionID,1,6))& "011"%>&intmode="+jMode+"&pRowID="+pRowID,"_blank","toolbar=no, status=yes, scrollbars");

			}
			
			//Ankit_15_12_2008
			function ReceiptOpen(jMode,pRowID)
			{
				var strsearch;
		        strsearch='';
			    window.open("../helps/HelpForm.aspx?HelpNo=662&IdField=hdAssoID&TextField=txtAssoName&TextAlso=T&SearchOn="+strsearch,"_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
			}
			function CallEntry()
            {
                var AssoID,AssoType,strTempStr;
                AssoID='';
                AssoType='';
                strTempStr ='';
                if(! IsBlank(document.Form1.txtAssoName.value))
                {
                    strTempStr=document.Form1.hdAssoID.value.split("|");
                    AssoType=strTempStr[0]
                    AssoID=strTempStr[1]
                    document.Form1.txtAssoName.value = '';
                    document.Form1.hdAssoID.value = '';
                    window.open("ReceiptEntry.aspx?OptionID=<%=strOptionID%>&intmode=1&pRowID=&AssoType="+ AssoType +"&AssoID="+ AssoID +"","_blank","toolbar=no, status=yes, scrollbars"); 
                }
                return ;
            }

		function Criteria()
			{
				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?ParamInfo=025&setDefValue=<%=strParamString%>&SetText=<%=Replace(Replace(strParamText,"#","%23"),"&","%26")%>&SearchID=hdParam&SearchText=hdParamText&SearchGo=btnSearchGo") ;
			}

		function Home()
			{
				parent.location="<%=CommonFxn.GMainPage%>";
			}
  	function CheckAll(obj)
		{
			var I ;
			if(document.Form1.chkRemove== null) return ;
			if(document.Form1.chkRemove.length ==undefined)		
			   document.Form1.chkRemove.checked = obj.checked;
			else
			    {
			        for(I=0; I<document.Form1.chkRemove.length; I++)
			        document.Form1.chkRemove[I].checked = obj.checked;
			    }
		}
		function pload()
    		{
             InitJS('ReceiptNav', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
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
				Dim blnAdd,blnDelete as boolean
			    blnAdd = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "011")
			     blnDelete = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "021")
			%>
			    <table cellspacing ='0' cellpadding='0' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
					    <td colspan='2'>&nbsp;Receipt(s)</td>
					    <td nowrap align="right">&nbsp;</td>
				    </tr>
				    <tr style="height:24">
					    <td noWrap align='left'>
						    &nbsp;Search
						    <input id="txtSearch" class="InputText" type="text" name="txtSearch" runat="server" />
						    <input id="btnSearchGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnSearchGo" runat="server" />
						    <input id="ButtMore" class="InputButtonBorder XXSmall" style="width: 70px;height: 20px" type="button" value="Adv Search" name="ButtMore" onclick="javascript:Criteria()" />
					    </td>
					   <td noWrap align='left'>&nbsp;<%=IIf(dtDtl.Rows.Count > 0, "Page ", "")%>&nbsp;
                        <input type="hidden" id="hdSelectedPage" name="hdSelectedPage" value='<%= intSelectedPage %>' />
                        <asp:label id="PageNo" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Green"></asp:label>&nbsp;
                        <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="<" name="btnPageBack" runat="server" />
                        <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value=">" name="btnPageNext" runat="server" />
                        &nbsp;&nbsp;
                       </td>
					    <td noWrap align='right'>
						    <%
						        'If blnAdd Then
						        Response.Write("<input id='btnReceipt' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='ReceiptOpen(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnReceipt'>&nbsp;")
						        'End If
				               
				                
						    %>	
					    </td>
				    </tr>
				  </table>
				  <!------------------------------------------------>
				  <%
		            Dim strAnchorString As String
		             Dim intIncr,intloop, intStartRow As Integer
				      intloop = 0 : intIncr = 0
				    
				    If Not dtDtl Is Nothing Then
				        If dtDtl.Rows.Count > 0 Then
				            intStartRow = (intSelectedPage * intPageSize)
				            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
				  '--------------------Put Column Headings--------------------------------------->
				              Response.Write("<tr>")
				              Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Receipt No</td>")
				              Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Name of Party</td>")
				              Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Receipt Date</td>")
				              Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Receipt Amount</td>")
				              Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Remarks</td>")
				               If dtDtl.Rows.Count > 0  Then
				                Response.Write("<td width='1%' nowrap align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
				                If dtDtl.Rows.Count > 1 Then
				                      Response.Write("<br><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
				                End If
				                Response.Write("</td>")
				            End If
				           Response.Write("</tr>")
				         
				            For intloop = intStartRow To dtDtl.Rows.Count - 1
				            
				                strAnchorString = ""
				                strAnchorString = "javascript:CallForm(" & Chr(34) & "CLM" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
				                If intloop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
				                '---------------------Temp Reciept No------------------------'
				                Response.Write("<tr>")
				                Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottomSilver'>")
				                Response.Write("<a class='Questions'  href='" & strAnchorString & "' >&nbsp;" &  FrontObject.removeZeros(Trim(dtDtl.Rows(intloop).Item("pRowID")), 3) & " </a>")
				                Response.Write("&nbsp;</td>")
				                
				                '------------------Name of Party----------------------------'
				               
				                Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottomSilver'>")
				                Response.Write("<a class='Questions'  href='" & strAnchorString & "' >&nbsp;" & Replace(dtDtl.Rows(intloop).Item("Name"), "'", "&#39;") & " </a>")
				                Response.Write("&nbsp;</td>")
				                
				                  '-------------------Receipt Date--------------------------------'
				                Response.Write("<td class='BorderRight BorderBottomSilver'>")
				                  Response.Write("<a class='Questions' href='" & strAnchorString & "' >&nbsp;" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(intloop).Item("RcptDt"), intDtFormat) & " </a>")
				                Response.Write("&nbsp;</td>")
				                				  
				                  '--------------------Amount Received--------------------------------'
				                Response.Write("<td class='BorderRight BorderBottomSilver'>")
				                  Response.Write("<a class='Questions'  href='" & strAnchorString & "' >&nbsp;" & Format(dtDtl.Rows(intloop).Item("RcptAmount"), "##,##0.00") & " </a>")
				                Response.Write("&nbsp;</td>")
				                
				                  
				                  '-------------------------Remarks------------------------------'
				                  
				                  Response.Write("<td  class='BorderLeft BorderRight BorderBottomSilver'>")
				                  Response.Write("<a name='Remarks' class='Questions SmallCaps' href='" & strAnchorString & "'>&nbsp;" & Replace(dtDtl.Rows(intloop).Item("RcptRemarks"), "'", "&#39;") & "</a>")
				                  Response.Write("&nbsp;</td>")
				              
				                ' Remove Checkbox
				                If blnDelete Then
				                    Response.Write("<td valign=top align=center class='BorderRightSilver BorderBottomSilver'>&nbsp;")
				                    Response.Write("<input type=checkbox id=chkRemAdd name=chkRemAdd value='" & dtDtl.Rows(intloop).Item("pRowID") & "'>")
				                    Response.Write("&nbsp;</td>")
				                End If
				                Response.Write("</tr>")
				               			           

				                intIncr += 1
				            Next
				            Response.Write("<tr><td class='FourPX' colspan=6>&nbsp;</td></tr>")
				            Response.Write("</table>")
				            '---------------------remove button -------------------------
				            If  blnDelete then
				                Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
				                Response.Write("<tr>")
				                Response.Write("<td align=right valign=top>")
	                        If blnDelete And intIncr > 0 then%>
						            <input id='btnRemove' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='submit' value='Remove' name='btnRemove' runat='server' />
					            <%end if
					                Response.Write("&nbsp;</td>")
					                Response.Write("</tr>")
					                Response.Write("</table>")
					        End if 
				     End If
				   End If
				%>
				  			   
			    <input type='hidden' id = 'hdParam' name='hdParam' value='<%=strParamString%>' />
			    <input type='hidden' id = 'hdParamText' name='hdParamText' value='<%=strParamText%>' />
			    <input type='hidden' id='hdAssoID' name ='hdAssoID' value='' />
			    <input type='text'  style=" width:0px; height:0px" id='txtAssoName' name= 'txtAssoName' onfocus='CallEntry()' value='' />
                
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
