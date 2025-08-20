<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ItemHelplist" CodeFile="ItemHelplist.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="hdrMadeupHelpList" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
      <div id="Div1" runat="server">
		<script type="text/javascript" language="javascript">

        function AddItem2PO(iHelpType=0)
			{
            var sProductID = "", sProductDesc ="", sProductIdText = "";
            sProductID = document.getElementById("cboProduct").value
            sProductIdText = document.getElementById("cboProduct")
            sProductDesc = sProductIdText.options[sProductIdText.selectedIndex].text;
            if(iHelpType=1)
                window.open("POItemAddEntry.aspx?OptionID=301061000&mode=2&ProductID="+ sProductID +"&ProductName="+ sProductDesc +"&Type=POITEMHELP");
            else
				window.open("POItemAddEntry.aspx?OptionID=301015000&mode=2&ProductID="+ sProductID +"&ProductName="+ sProductDesc +"&Type=POITEMHELP");
                // window.open("MadeUpHelpList.aspx?HelpNo=70&IdField=hdSetitemids&TextField=hdSetItem&TextAlso=T&FieldIndex=-1");
			}

		function selectme(pRowID,param,TrId,sImg,iLoop,IsSet) 
			{
               var  ColorString=GetAllColorID(iLoop);
               param=param+'~'+ColorString;
				<%
					response.write("if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & " != null)" & vbnewline)
					response.write("{" & vbnewline)
					response.write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=param;" & vbnewline)
                    response.write("window.opener.document.Form1." & HelpIdfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=pRowID;" & vbnewline)
					response.write("window.opener.document.Form1." & HelpBtnfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".onclick();" & vbnewline)
					response.write("}" & vbnewline)
				%>
                if(IsSet<1){
                hideRow(TrId);
                }
//				window.close();
			}
             function hideRow(TrId) {
           document.getElementById(TrId).style.display = "none";
       }
		function checkAll() {
				var I ;		
				if (document.Form1.chkname.length == undefined)
					{
						document.Form1.chkname.checked = document.Form1.chkAll.checked;
					}
				else 
					{
						for (I=0;I<document.Form1.chkname.length;I++)
							{
								document.Form1.chkname(I).checked = document.Form1.chkAll.checked;
							}
					}	
			} 		
		
	    function callSubmit() {
			    var I ;		
			    var IsAnyChecked = false;
				
			    if (document.Form1.chkname.length == undefined)
				    {
					    if (document.Form1.chkname.checked) 
							    return true;
				    }
				
			    for (I=0;I<document.Form1.chkname.length;I++)
				    {
						    if (document.Form1.chkname(I).checked) 
							    {	
								    return true;
							    }
				    }	
				
			    alert("Select Made-ups to remove");
			    return false;
		    }

	    function callform(jCallFrom,fabtype,prodId, pRowID){
			    var winObj;
			    if (fabtype==0)
				    winObj = window.open("ItemMasterEntry.aspx?OptionID=<%=strOptionID%>&RowID=" + pRowID + "&Mode=" + ((jCallFrom>1) ? 0 : 1) + "&ProdID="+prodId+"&FabSpecID=" + ((jCallFrom>1) ? 0 : jCallFrom ) + "");
			    else
				    winObj = window.open("ItemSetMasterEntry.aspx?OptionID=<%=strOptionID%>&RowID=" + pRowID + "&Mode=" + ((jCallFrom>1) ? 0 : 1) + "&ProdID="+prodId+"&FabSpecID=" + ((jCallFrom>1) ? 0 : jCallFrom ) + "");	
			    winObj.focus();
		    }
		
	    function callBack(){
			    var f=document.Form1;	
			    var strState="<%=strFrmState%>";
			    var arrState2=strState.split("~");
			    var arrState=arrState2[0].split("|");
			    strState = "";
			    for(i=0;i<arrState.length;i++)
			    {
				    if(i==4)
				    {
					    strState +=f.cboSearch.value +"|";
				    }
				    else if(i==5)
				    {
					    strState +=f.txtsearch.value +"|";
				    }
				    else
				    {
					    strState += arrState[i] +"|";
				    }
			    }
			    strState += "~"; 
			    parent.location="MadeupSelection.aspx?OptionID=<%=strOptionID%>&ProdID=<%=strProductID%>&frmstate=" + strState+"&Type=<%=intType%>";
		    }
          function AddFromItem(jCallFrom)
            {
            }
		function pload(){
                InitJS('MadeupHelpList', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
			}
		
		</script>
        <script type="text/javascript">
            function ColorOnClick(iRowIndex) {
                var HDCOLOR_ID = GetValueByID('HDCOLOR_' + iRowIndex);
                var TXTCOLOR_ID = GetValueByID('TXTCOLOR_' + iRowIndex);
                var TBL_OBJ = GetObjectByID('TBLCOLOR_' + iRowIndex);
                if (TBL_OBJ == null) return;
                var TBL_Index = TBL_OBJ.rows.length;
              
                var HDName = iRowIndex + '_' + TBL_Index;

                for (var c = 0; c < TBL_Index; c++) {
                    if (GetValueByID('HDCOLOR_' + iRowIndex) == GetValueByID('HDCOLORID_' + iRowIndex + '_' + c)) {
                        return;
                    }
                }
                var NewCell, sHTML = '', NewRow = TBL_OBJ.insertRow(TBL_Index);
                NewCell = NewRow.insertCell(0);

                for (var i = 0; i < 2; i++) {
                    NewCell = NewRow.insertCell(i);
                    switch (i) {
                        case 0:
                            sHTML = "<input type='text' id='TXTCOLORID_" + HDName + "' name='TXTCOLORID_" + HDName + "' value='" + TXTCOLOR_ID + "' readonly class='questext2 InputNoBorder'/>";
                            sHTML += "<input type='hidden' id='HDCOLORID_" + HDName + "' name='HDCOLORID_" + HDName + "' value='" + HDCOLOR_ID + "' />";
                            break;
                        case 1:
                            sHTML = "<img id='ImgColorDel_" + HDName + "' name='ImgColorDel_" + HDName + "' style='cursor: pointer;' alt='Delete Color' title='Delete Color' onClick=javascript:DeleteColor(" + iRowIndex + "," + TBL_Index + ")  src='../sysImages/delete.png' />";
                            break;
                        default:
                            break;
                    }
                NewCell.innerHTML = sHTML;
                NewCell.noWrap = 'nowrap';
                NewCell.css = 'questext2';
                jsTableSetCellFormat(NewCell, "", "questext2", "left", "top", "");
                jsTableSetCellBorder(NewCell, 0, 0, 0, 1);
                }
               
                SetValueByID('HDCOLOR_' + iRowIndex, '', '');
                SetValueByID('TXTCOLOR_' + iRowIndex, '', '');
            }
            function DeleteColor(iTBL,iTR) {
                var TBL_OBJ = GetObjectByID('TBLCOLOR_' + iTBL);
                if (TBL_OBJ == null) return;
                var TBL_Index = TBL_OBJ.rows.length;
                if ((TBL_Index - 1) == iTR) {
                    TBL_OBJ.deleteRow(iTR);
                }
                else {
                    //TBL_OBJ.deleteRow(iTR);
                    for (var d = iTR; d < TBL_Index; d++) {
                        if (d == TBL_Index-1) {
                            TBL_OBJ.deleteRow(d);
                        }
                        else {

                            SwapValueByID('TXTCOLORID_' + iTBL, '', d, d + 1);
                            SwapValueByID('HDCOLORID_' + iTBL, '', d, d + 1);
                            //SwapAttributeByID('ImgColorDel_' + iTBL, 'html', 'onClick', d, d + 1);

                           
                        }
                       
                    }
                }

            }
            function GetAllColorID(iRowIndex) {
                var TBL_OBJ = GetObjectByID('TBLCOLOR_' + iRowIndex);
                if (TBL_OBJ == null) return "";
                var TBL_Index = TBL_OBJ.rows.length;
                var str = '';
                for (var c = 0; c < TBL_Index; c++) {
                    if (str != '') {str += '^'; }
                    str += GetValueByID('HDCOLORID_' + iRowIndex + '_' + c) + '|' + GetValueByID('TXTCOLORID_' + iRowIndex + '_' + c);
                }
                return str;
            }
        </script>

       </div>
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID = "smMadeupHelpList" runat="server"></asp:ScriptManager>
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr class="GroupHead" style="height:22">
					<td align="left" colspan="2">&nbsp;<%=Iif(Trim(strItemDescr)="","Item",strItemDescr)%>&nbsp;Master
					</td>
					<td align="right" colspan="4">
						<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnHome" />
					</td>
				</tr>
				<tr  style="height:28">
					<td noWrap>&nbsp;Product&nbsp;
						<asp:dropdownlist id="cboProduct" runat="server" Height="22" Width="200px" Font-Size="X-Small" AutoPostBack="true"></asp:dropdownlist>&nbsp;
					</td>
					<td nowrap>Search:&nbsp;
						<input id="txtSearch" class='InputBorder' style="WIDTH: 100px" type="text" name="txtSearch" runat="server" /> 
							<input id="BtnSearchGo" type="button" value="Go" name="BtnSearchGo" class="InputButtonBorder XXSmall" runat="server"/>
					</td>
					<td nowrap align="right">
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

                        <input type="button" id="btnSubmit" runat="server" value="Add New SKU" name="btnSubmit" class="InputButtonBorder XXSmall" visible="false" onclick="javascript:AddItem2PO()" />
                        
					</td>                        
                   <td>                        
                        <%                        
                            If CommonFxn.GetOption("301061001") Then    'Add New Item
                                'OpenFormParamEx(jRootPath + "/" + "helps/HelpForm.aspx", "HelpNo=256&IdField=hdProdID&TextField=hdProdDescr&TextAlso=T&SearchOn=", "_blank", "toolbars=no, scrollbars, status=no, width=360, height=360", '');
                                Response.Write("<input id='btnStyle' class='InputButtonBorder XXSmall' onclick='javascript:jsOpenHelp(" & Chr(34) & "256" & Chr(34) & "," & Chr(34) & "hdProdDescr" & Chr(34) & "," & Chr(34) & "hdProdID" & Chr(34) & ")' type='button' value='Add' name='btnStyle' style='WIDTH: 60px; HEIGHT: 20px' tabindex='44' />")
                            End If
                        %>
                   </td>
                    
				</tr>
			</table>
			<%
				FillGrid()
			%>
			<input type="hidden" name='hdItemRowID' id='hdItemRowID'/>
            <input type="hidden" name="hdProdID" id="hdProdID" style="width:0px; height :0px" />
			<input type="text" name="hdProdDescr" id="hdProdDescr" style="width:0px; height :0px;"  onfocus="jsCallEntryForm()"/>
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
