<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.AddressDetail" CodeFile="AddressDetail.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrAddressdetail" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div>
    <script type="text/javascript" language="javascript">
			
		//-----Validations------------------------------------------
	function submitMe()					
		{	
			if(IsBlank(document.Form1.txtName.value) )
				{
					alert("Please specify <%=Replace(strAddDescr, "'", "&#39;")%>!"); //'
					document.Form1.txtName.focus();			
					return false;
				}
			if(IsBlank(document.Form1.hdText.value) )
				{
					alert("Please specify Country!"); //'
					document.Form1.hdText.focus();			
					return false;
				}	
			return true;
		}
		//----------------------------------------------------------

		//-------Help form------------------------------------------
		function EditGenDef(jGenID)
			{
				<%
					if CommonFxn.User.ContactType > 0 Then Response.Write("return;" & vbnewline)
				%>
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","_blank","toolbars=no, scrollbars, status=no, width=600, height=400");
				return;
			}
	    function openProfile(jComm,jCont)
		    {		
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserMaster.aspx?OptionID=301083000&CommunityID="+jComm+"&ContactID="+jCont,"_blank","toolbar=no, status=yes, scrollbars");
		    }

        function OpenHelp(HelpID, TextID, TextDS, SearchOn)
	        {
	            window.open("../../helps/HelpForm.aspx?HelpNo="+ HelpID +"&IdField="+TextID+"&TextField="+TextDS+"&TextAlso=T&SearchOn="+SearchOn+"","_blank","toolbars=no, scrollbars, status=yes, width=450, height=360");
	        }

       function ZoneHelp()
            {
                var TxtText;
				var txtID;
				TxtText="hdZone";
				txtID="hdZoneID";
				window.open("../../helps/HelpForm.aspx?HelpNo=15&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&SearchOn=","_blank","toolbars=no, scrollbars, status=no, width=360, height=360");
            }
        function CountryHelp()
			{
				window.open("../../helps/HelpForm.aspx?HelpNo=2&TextAlso=T&FieldIndex=-1","_blank","toolbars=no, scrollbars, status=no, width=360, height=360");
				document.Form1.txtCCode.value = '';
				
			}
			
		function CCode()				
			{
				var arr;
				arr=document.Form1.hdID.value.split('|');
				
				if(arr.length<2) return;
				document.Form1.txtCCode.value=arr[1];
				
			}	
		    	
		function Name()
			{
				if(IsBlank(document.Form1.txtDispName.value))
					document.Form1.txtDispName.value=document.Form1.txtName.value;
			}

		function back()
			{
				window.close();
			}	
		function pload()
			{
				if(<%=intAction%>==30) 
					{
						if(window.opener !=null && window.opener.document.Form1 !=null && window.opener.document.Form1.btnUpdate !=null)
						    {
						        if(window.opener.document.Form1.HdSaveShipTo != null && document.Form1.chkDefaultShipTo != null)
						             window.opener.document.Form1.HdSaveShipTo.value = (document.Form1.chkDefaultShipTo.checked ?'<%= strpRowID %>|1' :'<%= strpRowID %>|0');
								window.opener.document.Form1.btnUpdate.click();
						        window.close();
                            }
					}	
				<%
                    If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(790, 510, true); " & vbNewLine)
                    End If
				%>

                checkEmail(document.Form1.txtMail,1);
                checkWebURL(document.Form1.txtUrl,1);
                checkPhone(document.Form1.txtPhone1,1);
                checkPhone(document.Form1.txtPhone2,1);
                checkPhone(document.Form1.txtPhone3,1);
                checkPhone(document.Form1.txtFax,1);
				if(document.Form1.txtName != null) document.Form1.txtName.focus();
			}

		</script>
    </div>
		<form id="Form1" method="post" runat="server" onsubmit="return submitMe()">
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td noWrap align="left" colspan="6">
						<A name="Top">
							<%=Replace(strProfile, "'", "&#39;") & " - " & Replace(strAddDescr, "'", "&#39;")%> Details</A>
					</td>
					<td noWrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:back()" type="button" value="Exit" name="btnBack" tabindex='20'>
						&nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td noWrap align="right" valign="top" class="BorderRight BorderBottom">&nbsp;
						<%if intmode > 0 then%>
							<input id="btnUpdate" class="inputButtonBorder XXSmall" style="width: 60px; height: 20px" type="submit" value="Update" name="btnUpdate" runat="server" tabindex='19' />
						<%end if%>
						&nbsp;
					</td>
				</tr>
                <%
                Dim IsSeqNo as Boolean
                IsSeqNo = ( Trim(strAssociateTypeID) = "01" And (Val(strAddrType) = 35 Or Val(strAddrType) = 39 Or Val(strAddrType) = 42)) _
                    Or ( Trim(strAssociateTypeID) = "02" And (Val(strAddrType) = 35 Or Val(strAddrType) = 39 Or Val(strAddrType) = 42)) _
                    Or ( Trim(strAssociateTypeID) = "91" And (Val(strAddrType) = 35 Or Val(strAddrType) = 39 Or Val(strAddrType) = 42))
				'' -- Associate --------------------------------
				Response.Write("<tr height='22px'>")
					Response.Write("<td noWrap class='BorderLeft BorderRight BorderBottom questions' width='2%'>&nbsp;" & strProfile & "&nbsp;</td>")
					Response.Write("<td noWrap colspan='" & Iif(Val(strAddrType) < 30 And Trim(strAssociateTypeID) = "01",3,Iif(IsSeqNo,4,6)) & "' class='BorderRight BorderBottom BorderRight questions Bold'>")
					Response.Write("" & Replace(dtAddrDtl.Rows(0).Item("AssoDescr"), "'", "&#39;") & "")
					Response.Write("&nbsp;</td>")
				If Val(strAddrType) < 30 And Trim(strAssociateTypeID) = "01" Then
					Response.Write("<td noWrap class='BorderRight BorderBottom'>")
						Response.Write("<input type='checkbox' name='chkDefaultShipTo' id='chkDefaultShipTo' value=1 " _
                            & " " & IIf(intMode > 0, "", " disabled ") & " " _
                            & " " & IIf(Val(dtAddrDtl.Rows(0).Item("DefaultShipTo")) > 0, " checked ", "") & " />")
                        Response.Write("&nbsp;<a class='questext' " & IIf(intMode > 0, " href='javascript:SetCheckBox(document.Form1.chkDefaultShipTo)' ", "") & ">Ship To</a>")
					    Response.Write("&nbsp;&nbsp;#&nbsp;<input id='txtShipToSeq' name='txtShipToSeq' type='text' maxLength='4' value='" & Format(dtAddrDtl.Rows(0).Item("ShipToSeq"), "0") & "' " & IIf(intMode < 1, " readonly ", "") & " class='inputNoBorder' style='width:40px' tabindex='30' />")
                    Response.Write("</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom'>&nbsp;DC No.&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom'>")
						Response.Write("<input id='txtchrVal1' name='txtchrVal1' type='text' maxLength='100' value='" & Replace(dtAddrDtl.Rows(0).Item("chrVal1"), "'", "&#39;") & "' " & IIf(intMode < 1, " readonly ", "") & " class='inputNoBorder' style='width:100%' tabindex='31' />")
					Response.Write("</td>")
				Else If IsSeqNo Then
					Response.Write("<td noWrap class='BorderRight BorderBottom'>&nbsp;Seq No.&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom'>")
					    Response.Write("&nbsp;&nbsp;#&nbsp;<input id='txtShipToSeq' name='txtShipToSeq' type='text' maxLength='4' value='" & Format(dtAddrDtl.Rows(0).Item("ShipToSeq"), "0") & "' " & IIf(intMode < 1, " readonly ", "") & " class='inputNoBorder' style='width:40px' tabindex='30' />")
					Response.Write("</td>")
				End If
				Response.Write("</tr>")

				'' -- Name & Zone -----------------------------
				Response.Write("<tr>")
					Response.Write("<td noWrap class='BorderLeft BorderRight BorderBottom' width='2%'>&nbsp;Name<sup>*</sup>&nbsp;</td>")
					Response.Write("<td noWrap colspan='4' class='BorderRight BorderBottom'>")
						Response.Write("<input id='txtName' name='txtName' type='text' maxLength='100' value='" & Replace(IIf(Trim(dtAddrDtl.Rows(0).Item("Name")) <> "", dtAddrDtl.Rows(0).Item("Name"), dtAddrDtl.Rows(0).Item("AssoDescr")), "'", "&#39;") & "' onblur='javascript:Name()' " & IIf(intMode > 0, "", " readonly ") & " class='inputNoBorder Bold' style='width:80%' tabindex='1' />")
					Response.Write("</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom'>")
						Response.Write("&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "205" & Chr(34) & ")'>Zone</a>", "Zone") & "")
					Response.Write("&nbsp;</td>")
					Response.Write("<td nowrap class='BorderRight BorderBottom'>")
						Response.write("<input id='hdZone' name='hdZone' type='text' maxLength='100' value='" & Replace( dtAddrDtl.rows(0).item("Zone"), "'", "&#39;") & "' readonly class='inputNoBorder'  style='width:128px' >")
						Response.write("<input type=hidden value='" & dtAddrDtl.rows(0).item("ZoneID") & "' name='hdZoneID' id='hdZoneID' > ")
						if intmode<>0 then
                        Response.Write("<IMG style='CURSOR: pointer' onclick='ZoneHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' tabindex='10'>")
						end if
					Response.Write("</td>")
				Response.Write("</tr>")

				'' -- Display Name & Email -----------------------
				Response.Write("<tr>")
					Response.Write("<td noWrap class='BorderLeft BorderRight BorderBottom'>&nbsp;Display As&nbsp;</td>")
					Response.Write("<td noWrap colspan='4' class='BorderRight BorderBottom'>")
						Response.Write("<input id='txtDispName' name='txtDispName' type='text' maxLength='100' value='" & Replace(IIf(Trim(dtAddrDtl.Rows(0).Item("DisplayName")) <> "", dtAddrDtl.Rows(0).Item("DisplayName"), dtAddrDtl.Rows(0).Item("AssoDescr")), "'", "&#39;") & "' onblur='javascript:Name()' " & IIf(intMode < 1 Or (Val(strAssociateTypeID) = 91 And Trim(dtAddrDtl.Rows(0).Item("CoRowID")) <> "" And Val(strAddrType) = 1), " readonly ", "") & " class='inputNoBorder' style='width:100%' tabindex='2' />")
					Response.Write("</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' width='2%'>&nbsp;Email&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' style='width :20%'>")
						Response.write("<input id='txtMail' name='txtMail' type='text' maxLength='100' value='" & Replace( dtAddrDtl.rows(0).item("Email"), "'", "&#39;") & "' onblur='checkEmail(this,1)' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' style='width:100%' tabindex='11' />")
					Response.Write("</td>")
				Response.Write("</tr>")

				'' -- Web & Country code & City Code -------------
				Response.Write("<tr>")
					Response.Write("<td noWrap class='BorderLeft BorderRight BorderBottom' width='2%'>&nbsp;Web&nbsp;</td>")
					Response.Write("<td noWrap colspan='4' class='BorderRight BorderBottom '>")
						Response.write("<input id='txtUrl' name='txtUrl' type='text' maxLength='100' value='" & Replace( dtAddrDtl.rows(0).item("WebUrl"), "'", "&#39;") & "' onblur='checkWebURL(this,1)' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' style='width:100%' tabindex='3' />")
					Response.Write("</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' width='2%'>&nbsp;Code&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' style='width :20%'>")
						Response.write("<input id='txtCCode' style='width:40px' value='" & Replace( dtAddrDtl.rows(0).item("CountryCode"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' type='text' maxLength='10' name='txtCCode' tabindex='12' />-")
						Response.write("<input id='txtCityCode' style='width:40px' value='" & Replace( dtAddrDtl.rows(0).item("CityCode"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' type='text' maxLength='10' name='txtCityCode' tabindex='13' />")
					Response.Write("</td>")
				Response.Write("</tr>")
								
				'' -- Address & Phone1 -------------
				Response.Write("<tr>")
					Response.Write("<td noWrap rowspan='4' class='BorderLeft BorderRight BorderBottom' valign=Top>&nbsp;Address&nbsp;</td>")
					Response.Write("<td noWrap rowspan='2' colspan='4'  style='width :15%' class='BorderRight BorderBottom'>")
						Response.write("<textarea id='txtAddress' name='txtAddress' rows='3' cols='80' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,250)' tabindex='4'>" & dtAddrDtl.rows(0).item("Address") & "</textarea>")
					Response.Write("</td>")
					Response.Write("<td noWrap valign='top' class='BorderRight BorderBottom' rowspan='3' width='2%'>&nbsp;Phone&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom'>")
						Response.write("<input id='txtPhone1' name='txtPhone1' type='text' maxLength='50' value='" & Replace( dtAddrDtl.rows(0).item("PhoneNo1"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' onblur='checkPhone(this,1)' style='width:100%' tabindex='14' />")
					Response.Write("</td>")
				Response.Write("</tr>")

				'' -- Phone 2 ---------------
				Response.Write("<tr>")
				    Response.Write("<td noWrap class='BorderRight BorderBottom'>")
						Response.write("<input id='txtPhone2' name='txtPhone2' type='text' maxLength='50' value='" & Replace( dtAddrDtl.rows(0).item("PhoneNo2"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' onblur='checkPhone(this,1)' style='width:100%' tabindex='15' />")
					Response.Write("</td>")
				Response.Write("</tr>")
				
				'' -- City & Zip & Phone 3 --
				Response.Write("<tr>")
				    Response.Write("<td nowrap class='BorderRight BorderBottom' width='1%'>&nbsp;City&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom'  style='width :40%'>")
						Response.write("<input id='txtCity' name='txtCity' type='text' maxLength='60' value='" & Replace( dtAddrDtl.rows(0).item("City"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' style='width:100%' tabindex='5' />")
					Response.Write("</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' width='1%'>&nbsp;Zip&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' style='width :20%'>")
						Response.write("<input id='txtZip' name='txtZip' type='text' maxLength='20' value='" & Replace( dtAddrDtl.rows(0).item("Zip"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' style='width:100%' tabindex='6' />")
					Response.Write("</td>")
					
					Response.Write("<td noWrap class='BorderRight BorderBottom'>")
						Response.write("<input id='txtPhone3' name='txtPhone3' type='text' maxLength='50' value='" & Replace( dtAddrDtl.rows(0).item("PhoneNo3"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' onblur='checkPhone(this,1)' style='width:100%' tabindex='16' />")
					Response.Write("</td>")
				Response.Write("</tr>")
				
				'' -- State, Country, & Fax --
				Response.Write("<tr>")
				    Response.Write("<td noWrap class='BorderRight BorderBottom' width='1%'>&nbsp;State&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' style='width :40%'>")
						Response.write("<input id='txtState' name='txtState' type='text' maxLength='50' value='" & Replace( dtAddrDtl.rows(0).item("State"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' style='width:100%' tabindex='7' />")
					Response.Write("</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom'>")
						Response.Write("&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "185" & Chr(34) & ")'>Country<sup>*</sup></a>", "Country<sup>*</sup>") & "")
					Response.Write("&nbsp;</td>")
					Response.Write("<td nowrap class='BorderRight BorderBottom' >")
						Response.write("<input id='hdText' name='hdText' type='text' maxLength='100' value='" & Replace( dtAddrDtl.rows(0).item("CountryName"), "'", "&#39;") & "' readonly class='inputNoBorder'  style='width:128px' onfocus='javascript:CCode()'>")
                    Response.Write("<input type=hidden value='" & dtAddrDtl.Rows(0).Item("CountryID") & "' name='hdID' id='hdID' > ")
						if intmode<>0 then
                        Response.Write("<IMG style='CURSOR: pointer' onclick='CountryHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' tabindex='9'>")
						end if
					Response.Write("</td>")
					
					Response.Write("<td noWrap class='BorderRight BorderBottom'>&nbsp;Fax&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom'>")
						Response.write("<input id='txtFax' name='txtFax' type='text' maxLength='50' value='" & Replace( dtAddrDtl.rows(0).item("Fax"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " onblur='checkPhone(this,1)' class='inputNoBorder' style='width:100%' tabindex='17'>")
					Response.Write("</td>")
				Response.Write("</tr>")

				'' -- Port of Discharge --------------------------
                If Val(strAddrType) < 30 And (Trim(strAssociateTypeID) = "01"  Or Trim(strAssociateTypeID) = "02" ) Then
				    Response.Write("<tr>")
                        Response.Write("<td noWrap class='BorderLeft BorderRight BorderBottom'>")
					Response.Write("&nbsp;<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "177" & Chr(34) & ")'>" & Iif(Trim(strAssociateTypeID) = "02","Port of Loading","Port of Discharge") & "</a>&nbsp;")
					Response.Write("</td>")
					
                        Response.Write("<td noWrap colspan='4' class='BorderRight BorderBottom'>")
                        Response.Write("<input type='text' name='hdPortofDischargeDs' id='hdPortofDischargeDs' value='" & Replace(dtAddrDtl.Rows(0).Item("PortofDischargeDs"), "'", "&#39;") & "' readonly class='InputNoBorder questions' style='width:85%;' />")
                        Response.Write("<input type='hidden' name='hdPortofDischargeID' id='hdPortofDischargeID' value='" & dtAddrDtl.Rows(0).Item("PortofDischargeID") & "' />")
                        If intMode > 0 Then
                            Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "240" & Chr(34) & "," & Chr(34) & "hdPortofDischargeID" & Chr(34) & ", " & Chr(34) & "hdPortofDischargeDs" & Chr(34) & "," & Chr(34) & Chr(34) & ")' alt='Select Port of Discharge' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25' />")
                        End If
                        Response.Write("</td>")
                        Response.Write("<td noWrap class='BorderRight BorderBottom'>&nbsp;Port No.&nbsp;</td>")
                        Response.Write("<td noWrap colspan='2' class='BorderRight BorderBottom'>")
                        Response.Write("<input id='txtPortID' name='txtPortID' type='text' maxLength='100' value='" & Replace(dtAddrDtl.Rows(0).Item("PortID"), "'", "&#39;") & "' " & IIf(intMode < 1, " readonly ", "") & " class='inputNoBorder' style='width:100%' tabindex='31' />")
                        Response.Write("</td>")
                        
                        Response.Write("</tr>")
                        
                        '' -- Port of Discharge --------------------------
                        If Trim(strAssociateTypeID) = "02" Then
                            Response.Write("<tr>")
                            Response.Write("<td noWrap class='BorderLeft BorderRight BorderBottom'>&nbsp;Factory to Port&nbsp;</td>")
					
                            Response.Write("<td noWrap class='BorderRight BorderBottom'>")
                            Response.Write("<input id='txtTrasportDays' name='txtTrasportDays' type='text' maxLength='10' value='" & Val(dtAddrDtl.Rows(0).Item("TrasportDays")) & "' " & IIf(intMode < 1, " readonly ", " onchange='checkInteger(this,0)' ") & " class='inputNoBorder' style='width:100%;text-align:right' tabindex='31' />")
                            Response.Write("</td>")

                            Response.Write("<td noWrap colspan='3' class='BorderRight BorderBottom'>&nbsp;days&nbsp;</td>")

                            Response.Write("<td noWrap class='BorderRight BorderBottom'>&nbsp;Padding Days&nbsp;</td>")
                            Response.Write("<td noWrap colspan='2' class='BorderRight BorderBottom'>")
                            Response.Write("<input id='txtPaddingDays' name='txtPaddingDays' type='text' maxLength='10' value='" & Val(dtAddrDtl.Rows(0).Item("PaddingDays")) & "' " & IIf(intMode < 1, " readonly ", " onchange='checkInteger(this,0)' ") & " class='inputNoBorder' style='width:60px;text-align:right' tabindex='31' />&nbsp;days")
                            Response.Write("</td>")
                        
                            Response.Write("</tr>")
                        End If

                End If
                
				'' -- Account No. & Swift Code -------------------
				If Val(strAddrType) = 35 Then
				    Response.Write("<tr>")
					Response.Write("<td noWrap class='BorderLeft BorderRight BorderBottom'>&nbsp;Account No.&nbsp;</td>")
					Response.Write("<td noWrap colspan='2' class='BorderRight BorderBottom'>")
						Response.Write("<input id='txtchrVal1' name='txtchrVal1' type='text' maxLength='100' value='" & Replace(dtAddrDtl.Rows(0).Item("chrVal1"), "'", "&#39;") & "' " & IIf(intMode < 1, " readonly ", "") & " class='inputNoBorder' style='width:100%' tabindex='31' />")
					Response.Write("</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' width='2%'>&nbsp;Swift Code&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' style='width :20%'>")
						Response.write("<input id='txtchrVal2' name='txtchrVal2' type='text' maxLength='100' value='" & Replace( dtAddrDtl.rows(0).item("chrVal2"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' style='width:100%' tabindex='32' />")
					Response.Write("</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' width='2%'>&nbsp;Telex&nbsp;</td>")
					Response.Write("<td noWrap class='BorderRight BorderBottom' style='width :20%'>")
						Response.write("<input id='txtchrVal3' name='txtchrVal3' type='text' maxLength='100' value='" & Replace( dtAddrDtl.rows(0).item("chrVal3"), "'", "&#39;") & "' " & iif(intMode>0,""," readonly ") & " class='inputNoBorder' style='width:100%' tabindex='33' />")
					Response.Write("</td>")
				    Response.Write("</tr>")
                End If
				Response.Write("<tr><td noWrap class='BorderBigSepBottom' colspan='7'>&nbsp;</td></tr>")
				'' ===============================================================================================
				
				Response.Write("<tr><td colspan='7' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td></tr>")
			%>
            </table>
			<input type='hidden' name='hidsub' id='hidsub' value="<%=(strGenTypeID & "," & strAssoID & "," & strAssoType & "," & strAddrType & "," & intMode & "," & strpRowID)%>" />
		</form>
	</body>
</html>
