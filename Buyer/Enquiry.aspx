<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Enquiry" CodeFile="Enquiry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Menu" TagPrefix="cc1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEnquiry" runat="server">
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
        <script src="../Scripts/jquery-1.10.2.js" type="text/javascript"></script>
        <script src="../Scripts/jquery-ui.js" type="text/javascript"></script>
        <link href="../Scripts/jquery-ui.css" rel="stylesheet" type="text/css" />
        <script type="text/javascript" language="javascript">
		
    // =================== Customer Combo ===========================================================================
			function Buy(id, id_type, buy)
				{
					this.id = id;
					this.id_type = id_type;
					this.buy = buy;
				}
			BuyArray = new Array(
                <%
    				Dim i as integer
	    			If cboMRTeam.Items.Count > 0 And cboTeam.SelectedValue <> "" Then 
				        If Not isNothing(dtCust) then 
				            For i = 0 to dtCust.Rows.Count - 1
					            Response.Write("new Buy(" & Chr(34) & dtCust.Rows(i).Item("CustomerID") & Chr(34) & "," _
					                & Chr(34) & dtCust.Rows(i).Item("DeptID") & Chr(34) & "," _
					                & Chr(34) & dtCust.Rows(i).Item("DeptDescr") & Chr(34) & ")" _
					                & Iif(i <> dtCust.Rows.Count - 1, ", ", "") )
				            Next
				        End If
				    End If
				   %>
				);
	
		
		function Customer(xobj)
		    {
		        var j=0;
		        var sel_type_index;
	            sel_type_index = xobj;
				var temp;
				for (i = document.Form1.cboDept.options.length; i >= 0; i--) 
				    document.Form1.cboDept.options[i] = null; 

				for (i=0;i<BuyArray.length;i++)
					{
						if(BuyArray[i].id==sel_type_index)
						{
							document.Form1.cboDept.options[j] = new Option(BuyArray[i].buy);
				            document.Form1.cboDept.options[j].value = BuyArray[i].id_type;
                            if(document.Form1.cboDept.options[j].value == GetValueByID('hdDeptID'))
                                document.Form1.cboDept.options.selectedIndex = j;
				            j++;
						}
					}
				document.Form1.cboDept.disabled = (document.Form1.cboDept.options.length < 2)
				document.Form1.cboDept.style.visibility = ( (document.Form1.cboDept.options.length < 1) ? 'hidden' : '');
		    }
    // =================== End - Customer Combo =====================================================================

    // =================== Save Validations =========================================================================
		function CallSubmitButton()
		    {
		        if(document.Form1.cboDept != null) document.Form1.cboDept.disabled = false;
                FollowUp_Save();
                return true;		        
		    }
    // =================== End - Save Validations ===================================================================



     function PrintDocs(jrptType, jRowID, jModule, jMode) {
            if (jMode > 0)
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID=" + jRowID + "&module=" + jModule + "&rptType=" + jrptType + "");
            else
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=" + jRowID + "&rptType=" + jrptType + "");
            return false;
        }

    // =================== Help & masters ===========================================================================

		function CallForms(jNo)
		    {
		       switch (jNo) {
    		        case 1 : 
    		            window.open("../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=01&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		   	        break;
    		        case 2 : 
    		            window.open("../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=99&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 3 : 
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 4 : 
				        var jCustID=''
				        if(document.Form1.cboCustomer != null) jCustID = document.Form1.cboCustomer.value;
				            else if( document.Form1.hdCustomerID != null) jCustID = document.Form1.hdCustomerID.value;
				        if(!IsBlank(jCustID))
    		                window.open("../Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jCustID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 5 : 
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
    		        case 6 : 
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=90&OptionID=301087000&AssociateTypeID=&AssoType=&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        default:	
    		            break;	
    		        }		
    		        	
		    }	
    // =================== End - Help & masters =====================================================================

		function Close()
			{
				window.close();
			}

		function pload()
			{
				<%
				    If intCloseMe = 1 Then
				        Response.Write("parent.location = 'POEntry.aspx?OptionID=" & strOptionID & "&intmode=2&pRowID=" & strpRowID & "';" & vbNewLine)
				        Response.Write("return;" & vbNewLine)
				    End If
				    
				    If cboMRTeam.Items.Count > 0 Then
				        Response.Write("if(document.Form1.cboCustomer != null)" & vbNewLine)
				        Response.Write("Customer(document.Form1.cboCustomer.value);" & vbNewLine)
				        Response.Write("else if( document.Form1.hdCustomerID != null && !IsBlank(document.Form1.hdCustomerID.value))" & vbNewLine)
				        Response.Write("Customer(document.Form1.hdCustomerID.value);" & vbNewLine)
				    End If

	                If Not Page.IsPostBack Then
        	            Response.Write(" jsSetWindowPosition(560, 440, true);" & vbNewLine)
	                End If
				%>
			}

        function ShowImages(QRHdrID, i) {
            SetAttributeByID('imgDigitals','','display','none');
            FollowUp_SelectedImgIndex = -1;
            jsC1Window_ShowWithOutUrl('C1Window1', '', 'Digitals ...', 1, false, true, 800, 515, true);
            arrIndex = i;
            showImage(1);
        }

        function showImage(CalledFrom) {
            FollowUp_ImgArray = imgArray[arrIndex].split('|!');
            if ((CalledFrom == 0 && FollowUp_SelectedImgIndex < 1) || (CalledFrom == 1 && (FollowUp_SelectedImgIndex + 1) >= FollowUp_ImgArray.length)) return;            
            FollowUp_SelectedImgIndex = (CalledFrom == 0 ? --FollowUp_SelectedImgIndex : ++FollowUp_SelectedImgIndex);
            SetAttributeByID('imgDigitals', '', 'src', jRootPath + '/ImageThumb/frmThumbNail.aspx?ImageName=' + FollowUp_ImgArray[FollowUp_SelectedImgIndex].split('~')[4] + '&Width=510&Height=300');
            SetAttributeByID('anchDigitals', '', 'href', jRootPath + '/Helps/DownloadFile.aspx?PathToken=' + FollowUp_ImgArray[FollowUp_SelectedImgIndex].split('~')[5] + '&FileName=Output/Enclousers/' + FollowUp_ImgArray[FollowUp_SelectedImgIndex].split('~')[6]);

            SetAttributeByID('imgDigitals', '', 'display', '');

            SetAttributeByID('imgDigitalsLeft', '', 'display', (FollowUp_SelectedImgIndex > 0 ? '' : 'none'));
            SetAttributeByID('imgDigitalsRight', '', 'display', (FollowUp_SelectedImgIndex + 1 >= FollowUp_ImgArray.length ? 'none' : ''));
            //Set Title
            SetValueByID('tdFollowUp_ImgTitle', 'html', FollowUp_ImgArray[FollowUp_SelectedImgIndex].split('~')[3]);          
        }
        </script>
    </div>
    <form id="Form1" method="post" runat="server">
    <asp:ScriptManager runat="server" ID="Enquiry">
    </asp:ScriptManager>
    <table cellpadding="2" cellspacing="0" width="100%" border="0">
        <%  FrontObject.GetPageHeader("Enquiry", False, False, 3, 1, "Enquiry", "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")%>
        <tr height='26'>
            <td align="left" colspan="3" valign="top" class="BorderLeft BorderBottom">&nbsp;                
                <input type="submit" id="btnClose" name="btnClose" value="Close..." runat="server" class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
                <input type="submit" id="btnDelete" name="btnDelete" value="Delete..." runat="server" class="InputButtonBorder XXSmall" style="width: 60px; height: 20px; visibility: hidden" />
            </td>
            <td nowrap colspan='3' align='right' class="BorderBottom BorderRight">               
                    <% If intMode > 0 Then%>
                            <input id="btnSubmit" name="btnSubmit" class="InputButtonBorder XXSmall" onclick="return CallSubmitButton();" style="width: 60px;height: 22px" type="submit" value="Update" runat="server" TabIndex='69' />							
					
                    <input id="btnPrint" name="btnPrint" class="InputButtonBorder XXSmall" style="width: 60px;
                    height: 22px" type="submit" value="Print" runat="server" />
                    <% End if %>
            </td>
        </tr>
        <%If lblErrorMsg.Visible Then%>
        <tr>
            <td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">
                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="XX-Small"
                    ForeColor="Red"></asp:Label>&nbsp;
            </td>
        </tr>
        <%End If%>
        <tr>
            <td width='10%' class="BorderLeft BorderRight BorderBottom" width="2%" nowrap align="left">
                &nbsp; <a href="javascript:CallForms(1)" id="aMRTeam" class="questions">MR Team&nbsp;</a>
            </td>
            <td width='40%' colspan="<%= IIf(intMode > 0,"1","3") %>" class="BorderRight BorderBottom">
                <asp:DropDownList ID="cboMRTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex="43" AutoPostBack="True">
                </asp:DropDownList>
                <%
                    If Not cboMRTeam.Visible And cboMRTeam.Items.Count > 0 Then
                        Response.Write("&nbsp;" & cboMRTeam.SelectedItem.Text & "&nbsp;")
                    ElseIf Not cboMRTeam.Visible Then : Response.Write("&nbsp;")
                    End If
                %>
            </td>

            <%If intMode > 0 Then%>
            <td width='10%' nowrap class="BorderRight BorderBottom questext2" width="25%" align="left">&nbsp;Status&nbsp;
            </td>
            <td width='40%' class="BorderRight BorderBottom" width="25%">
                <asp:DropDownList ID="cboStatus" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" >
                </asp:DropDownList>
            </td>
            <%End If %>

        </tr>
        <%If cboMRTeam.Items.Count > 0 Then%>
        <tr>
            <td class="BorderLeft BorderRight BorderBottom" width="2%" align="left">
                &nbsp; <a href="javascript:CallForms(2)" id="aTeam" class="questions">Team&nbsp;</a>
            </td>
            <td colspan="<%= IIf(intMode > 0,"1","3") %>" class="BorderRight BorderBottom">
                <asp:DropDownList ID="cboTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex="41" AutoPostBack="False">
                </asp:DropDownList>
                <%
                    If Not cboTeam.Visible And cboTeam.Items.Count > 0 Then
                        Response.Write("&nbsp;" & cboTeam.SelectedItem.Text & "&nbsp;")
                    ElseIf Not cboTeam.Visible Then : Response.Write("&nbsp;")
                    End If
                %>
            </td>
            <%If intMode > 0 Then%>
            <td width='10%' nowrap class="BorderRight BorderBottom questext2" width="2%" align="left">&nbsp;Mode Of Communication&nbsp;
            </td>
            <td width='40%' class="BorderRight BorderBottom questext2 Bold" width="25%">
                <asp:DropDownList ID="cboEnqSource" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" >
                </asp:DropDownList>
            </td>
            <%End If %>
        </tr>
        <tr>
            <td width='10%' nowrap class="BorderLeft BorderRight BorderBottom" width="2%" align="left">
                &nbsp; <a href="javascript:CallForms(3)" id="aCustomer" class="questions">Customer&nbsp;</a>
            </td>
            <td width='40%' class="BorderRight BorderBottom" width="25%">
                <asp:DropDownList ID="cboCustomer" runat="server" Height="22" Width="100%" Font-Size="X-Small"
                    TabIndex="43" onchange='javascript:Customer(this.value)'>
                </asp:DropDownList>
                <%
                    If Not cboCustomer.Visible And cboCustomer.Items.Count > 0 Then
                        Response.Write("&nbsp;" & cboCustomer.SelectedItem.Text & "&nbsp;")
                    ElseIf Not cboCustomer.Visible Then : Response.Write("&nbsp;")
                    End If
                    Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & cboCustomer.SelectedValue & "' />")
                %>
            </td>
            <td width='10%' nowrap class="BorderRight BorderBottom" width="25%" align="left">
                <a href="javascript:CallForms(4)" id="aDept" class="questions">&nbsp;Department</a>&nbsp;
            </td>
            <td width='40%' class="BorderRight BorderBottom" width="25%">
                <%                    
                    Response.Write("<select id='cboDept' name='cboDept' Font-Size='X-Small' style='WIDTH: 100%; visibility: hidden'></select>")
                    Response.Write("<input type='hidden' name='hdDeptID' id='hdDeptID' value='" & strDeptID & "' />")
                %>
            </td>
        </tr>
        
        <%If intMode > 0 Then%>
        <tr>
            <td width='10%' nowrap class="BorderLeft BorderRight BorderBottom questext2" width="2%"
                align="left">
                &nbsp;&nbsp;Enquiry No.&nbsp;
            </td>
            <td width='40%' class="BorderRight BorderBottom questext2 Bold" >
                <%
                    Response.Write("&nbsp;" & FrontObject.removeZeros(strpRowID, 3))
                %>
            </td>
            <td width='10%' nowrap class="BorderRight BorderBottom questext2" width="25%" align="left">&nbsp;Enquiry Date&nbsp;
            </td>
            <td width='40%' class="BorderRight BorderBottom" width="25%">
                <%                    
                    Response.Write(FrontObject.GetC1DateTextHTML("txtEnquiryDate", "hdEnquiryDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("EnquiryDt"))))
                %>
            </td>
        </tr>
        <tr>
            <td width='10%' nowrap class="BorderLeft BorderRight BorderBottom questext2" width="2%"
                align="left">
                &nbsp;&nbsp;Subject&nbsp;
            </td>
            <td width='90%' colspan="3" class="BorderRight BorderBottom questext2 Bold" >
               <input type="text" id="txtSubject" class="InputNoBorder" maxlength="100" style="width:50%" name="txtSubject" value="<%= dtHdr.Rows(0).Item("Subject")%>" />
            </td>            
        </tr>
        <%End If %>

        <tr>
            <td colspan="4" class="FourPX" nowrap>
                &nbsp;
            </td>
        </tr>
        <% If cboTeam.Items.Count > 0 And (cboCustomer.Items.Count > 0) Then%>
        <tr>
            <td colspan="4" align="center" nowrap>
                &nbsp;
                <%If blnAdd Then%>
                    <input type="submit" name="btnGenerate" id="btnGenerate" value="Generate Enquiry" runat="server" class="InputButtonBorder XXSmall" style="width: 360px; height: 20px" />
                <%End If %>
            </td>
        </tr>
        <%End If%>
        <%End If%>
        
        <%If intMode > 0 Then%>
        <tr>
            <td colspan="4" class="FourPX" nowrap>
            <input type="button" value="Add New FollowUp" class="InputButtonBorder " style="float:right; height:22px; margin-right:20px; margin-bottom:1px;" id="btnAddRate" name="btnAddRate" onclick="FollowUp_AddNewRow()">
               <table id='FollowUp_Table' cellspacing="0" cellpadding="1" width="100%" border="0">
               </table>
            </td>
        </tr>
        <%End If %>

        <tr>
            <td colspan="4" class="FourPX" nowrap>
                &nbsp;<br />
                <br /><br /><br /><br /><br /><br /><br />
            </td>
        </tr>
        <%  FrontObject.GetPageFooter("Enquiry", False, False, 3, 1, "&nbsp;Use the above links to navigate to the respective masters and add particular(s).<br /> &nbsp;Refresh the page to proceed further.", "")%>
    </table>

    <input type="hidden" id="hdEnquiryID" name="hdEnquiryID" value="<%=strpRowID %>" />
    <input type="hidden" name="hdFollowUp_Save" id="hdFollowUp_Save" />

    <cal1:c1calendar id="c1DatePickerControl" bordercolor="Black" runat="server" height="170px"
        width="200px" weekdayformat="FirstTwoLetters" showweeknumbers="false" popupmode="true"
        tooltipdateformat="dd-MM-yyyy" visualstyle="Office2007Blue" visualstylepath="~/App_Themes/"
        useembeddedvisualstyles="true" cultureinfo="en-US" clientonafterclose="HideC1Calendar">
            </cal1:c1calendar>
    <!-- --------------C1 Window--------------------------------------------------- -->
    <div id='dvWin'>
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
    </div>
    <cw1:C1Window ID="C1Window1" runat="server" StartPosition="Manual" AllowMove="False"
        OnEscPressedClose="True" AutoExpand="True" ImageHeight="0" ImageWidth="0">
        <CaptionButtons>
            <CollapseExpandButton Visible="False"></CollapseExpandButton>
            <CloseButton Visible="True"></CloseButton>
            <Icon Visible="False"></Icon>
            <MaximizeButton Visible="False"></MaximizeButton>
            <MinimizeButton Visible="False"></MinimizeButton>
            <PinButton Visible="False"></PinButton>
            <ReloadButton Visible="False"></ReloadButton>
        </CaptionButtons>
        <ContentTemplate>
            <table width="100%" cellpadding="0" cellspacing="0" height="100%" border="0">
                <tr style='height: 35px;'>
                    <td valign="middle" align="left" style="background-color: #eee;" width='10%'>
                    </td>
                    <td style="font-size: 12px; color: #333;" width="80%" align="center" valign="middle">
                        <div id="tdFollowUp_ImgItem" style="background-color: #F2F9FF; padding: 4px; width: 100%; height: 25px; line-height: 25px;
                            text-align: left;">
                        </div>
                    </td>
                    <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                    </td>
                </tr>
                <tr>
                    <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                        <img id="imgDigitalsLeft" onclick='showImage(0);' style='cursor: pointer; display: none;'
                            alt='' src="../SysImages/SliderLeftArrow.png" />
                    </td>
                    <td width="80%" align="center" valign="middle" height="100%">
                        <a id='anchDigitals' href='' target="_blank">
                            <img id='imgDigitals' name='imgDigitals' alt='' src="" />
                        </a>
                    </td>
                    <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                        <img id='imgDigitalsRight' onclick='showImage(1);' style='cursor: pointer;' alt=''
                            src="../SysImages/SliderRightArrow.png" />
                    </td>
                </tr>
                <tr style='height: 50px;'>
                    <td valign="middle" align="center" style="background-color: #eee;" width='10%'>
                    </td>
                    <td width="80%" id="tdFollowUp_ImgTitle" style="font-size: 12px; color: #666;"
                        name="tdFollowUp_ImgTitle" align="center" valign="middle">
                    </td>
                    <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                    </td>
                </tr>
            </table>
        </ContentTemplate>
    </cw1:C1Window>
    <!-- -------------------------------------------------------------------------- -->
    </form>
</body>
</html>
