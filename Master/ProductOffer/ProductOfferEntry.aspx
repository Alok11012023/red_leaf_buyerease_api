<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ProductOfferEntry" CodeFile="ProductOfferEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrProductOfferEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pLoad()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
           
    var i;
	//-------- Currency Conversion --------------------------------------------------//
	function SetCurrConvCaption()
            {
                if(document.all.ancConvRate != null)
                document.all.ancConvRate.innerHTML = 'Conv. To ' + allTrim(document.Form1.cboCurrency.children[document.Form1.cboCurrency.selectedIndex].text);
            }
    //-------------------------------------------------------------------------------------
	function AddItemDetails()
	        {
           	    <%
                      response.write("tblItem.heading = 'Sr No.|Active|Item No.|Description|Rate|Offer Rate| Remove';")
                      DisplayChild()
			    %>
	        }
    function OpenSourceHelp(jSourceID, jIDFld, jDsFld)
        {
            switch (jSourceID)
                {
                    case '1':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/helps/HelpForm.aspx?HelpNo=230&IdField="+jIDFld+"&TextField="+jDsFld+"&TextAlso=T&SearchOn=&HelpType=&FieldIndex=");
                            break;
                    case '2':
        				    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/helps/HelpForm.aspx?HelpNo=790&IdField="+jIDFld+"&TextField="+jDsFld+"&TextAlso=T&SearchOn=&HelpType=&FieldIndex=");
                            break;
                    default:
                            break;
                }
        }
    //--------------------Adding Items-----------------------------------------------
	function AddItem2Catalog(jType)
			{
	          if (jType== '1')
	            {
                    window.open('AddFinishedGoodItems.aspx?OptionID=301061000&intmode=1&IdField=hdSetColorID&TextField=hdSetItem&CustID=&VRID=');
	            }
	          else
	            {
                    window.open('AddUnderDevlopmentLibrary.aspx?OptionID=301061000&intmode=1&IdField=hdSetColorID&TextField=hdSetItem&CustID=&VRID=<%=dtHdr.Rows(0).Item("SourceID")%>');
	            }
		    }
	function CallItemDtlForm()
		    {
                var strItemID, strItem, strMode;
			    var strValue, jItemString, strProdID, strProdDscr, strRate, strItemID;
			    var strItemRef, strItemName, strItemCode, strCatMode, sType;

			    jItemString = "";
			    strMode = "";
			    strCatMode = "";
			    strProdID = "";
			    strProdDscr = "";
			    strItemRef = "" ;
			    strItemName = "";
			    strItemCode = "";
			    strItemID = "";

                if(IsBlank(document.Form1.hdSetItem.value)) return;
                    strMode = document.Form1.hdSetItem.value.split('|');

                    strItemID = allTrim(strMode[0]);
                    strCatMode = allTrim(strMode[1]);
                    document.Form1.hdSetColorID.value='';
                    document.Form1.hdSetItem.value='';

    	            if(IsBlank(strCatMode))
    	                {
                            jItemString = ProductOfferEntry.GetItemDscr2(strItemID).value;
                            sType = 2;
    	                }
                    else
                        {
                            jItemString = ProductOfferEntry.GetItemDscr(strItemID).value;
                            sType = 1;
                        }
			        arrSize = jItemString.split('@#$');
		            arrItem = arrSize[0].split('|!|');

                   if(arrItem.length > 1)
                        {
                            if(!IsBlank(arrItem[0]))
                            strProdDscr = arrItem[1];
                            strProdID = arrItem[0];
                            strProdDescr = arrItem[5];
                            strpramid = 0
                            strItemID = arrItem[2];
                            strItemCode = arrItem[3];
                            strRate = arrItem[4];
                        }
                strValue = "&nbsp;|" + strProdDscr + "|" + strItemCode;
				tblItem.addItem(strValue, 'New '+ tblItem.records, <%=intMode%>, strItemID, strProdID, strRate, 0, 0, sType);
		    }
	function callSubmit()
            {
                if(IsBlank(document.Form1.txtCatName.value))
                    {
                        alert('Catalog Name Can not be Blank!');
                        document.Form1.txtCatName.focus();
                        return false;
                    }
                if (IsBlank(document.Form1.txtVendorID.value))
                    {
                        alert('Please specify the Vendor!');
                        document.Form1.txtVname.focus();
                        return false;
                    }
        <%if dtHdr.Rows(0).Item("pRowID") <> "" Then%>

                if(!SaveItemDetails()) return false;
        <%End if%>                
                return true;
            }
 function SaveItemDetails()
        {
             var jRowKey = '', jAllRowKey = '';
             var k, str = '', jFldSep = '!~|';
             if(document.Form1.hdItempRowID == null) return;
             
             if(document.Form1.hdItempRowID.length == null)
                    {
                        str += ((str=='') ? "" : "|~!") + document.Form1.hdItempRowID.value
                            + jFldSep + document.Form1.hdItemID.value
                            + jFldSep + document.Form1.txItemtRate.value
                            + jFldSep + document.Form1.hdType.value
                            + jFldSep + document.Form1.hdnew.value
                            + jFldSep + ((document.Form1.chkActCode.checked) ? 1 : 0)
                            + jFldSep + ((document.Form1.chkItemRemove.checked) ? 1 : 0);
                    }
                else
                    {
                        for(k=0;k<document.Form1.hdItempRowID.length;k++)
                           {
                                    jRowKey = document.Form1.hdItemID[k].value +'|';
    		                        if(jAllRowKey.indexOf(jRowKey) >= 0 && document.Form1.chkItemRemove[k].checked==false)
			                            {
                                            alert("The Item is duplicate!")
                                            document.Form1.txtProdDes[k].focus();
                                            return false;
			                            }
                                jAllRowKey += jRowKey;
                                str += ((str=='') ? "" : "|~!") + document.Form1.hdItempRowID[k].value 
                                    + jFldSep + document.Form1.hdItemID[k].value
                                    + jFldSep + document.Form1.txItemtRate[k].value
                                    + jFldSep + document.Form1.txtofferRte[k].value
                                    + jFldSep + document.Form1.hdType[k].value
                                    + jFldSep + document.Form1.hdnew[k].value
                                    + jFldSep + ((document.Form1.chkActCode[k].checked) ? 1 : 0)
                                    + jFldSep + ((document.Form1.chkItemRemove[k].checked) ? 1 : 0);
                          }
                    }
            document.Form1.hdSaveItem.value = str;
            return true;          
        }
    function SaveIUserDetails()
            {
                 var jRowKey = '', jAllRowKey = '';
                 var k, str = '', jFldSep = '!~|';
                 if(document.Form1.hdUserRowID == null) return;
             
                 if(document.Form1.hdUserRowID.length == null)
                        {
                            str += ((str=='') ? "" : "|~!") + document.Form1.hdUserRowID.value
                                + jFldSep + document.Form1.hdUserID.value
                                + jFldSep + ((document.Form1.chkUser.checked) ? 1 : 0)
                                + jFldSep + ((document.Form1.chkUserRemove.checked) ? 1 : 0);
                        }
                    else
                        {
                            for(k=0;k<document.Form1.hdUserRowID.length;k++)
                               {
                                        jRowKey = document.Form1.hdUserID[k].value +'|';
//    		                            if(jAllRowKey.indexOf(jRowKey) >= 0 && document.Form1.chkUserRemove[k].checked==false)
//			                                {
//                                                alert("The Item is duplicate!")
//                                                document.Form1.txtProdDes[k].focus();
//                                                return false;
//			                                }
//                                    jAllRowKey += jRowKey;
                                    str += ((str=='') ? "" : "|~!") + document.Form1.hdUserRowID[k].value
                                        + jFldSep + document.Form1.hdUserID[k].value
                                        + jFldSep + ((document.Form1.chkUser[k].checked) ? 1 : 0)
                                        + jFldSep + ((document.Form1.chkUserRemove[k].checked) ? 1 : 0);
                              }
                        }
                document.Form1.hdSaveUser.value = str;
                return true;          
            }

    //--------------------End-----------------------------------------------
    function CallForm(jGenID,jRowID, jType, jType2, jType3)
			{
				switch (jGenID) {
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx"+"?GenTypeID=10&OptionID=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|"+(jType==null ? "" : jType)+"","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VEN' :     // Vendor
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionID=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|"+(jType==null ? "" : jType)+"","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'COLIST' :     // Company
    		                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=90&OptionID=301087000&AssociateTypeID=&AssoType=&AssoID=&Mode=1&Param=1|"+(jType==null ? "" : jType)+"","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'COENTRY' :     // Company
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=90&OptionId=301087000&AssociateTypeID=91&AssoType=91&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEM' :     // Team
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=99&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'LR' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'ITEM' :     // Item
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'SET':     // Item Set
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'TNA':     // TnA
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnATranx.aspx?OptionID="+jType+"&POItemRowID="+jRowID+"");
            				break;
            		case 'CAL':     // TnA Calander
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnACalendar.aspx?OptionID="+jType+"&POItemRowID="+jRowID+"");
            				break;
            		case 'COM':     // Comment
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=1&MoreParam="+jType3+"&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }
    //----------------------------------------------------------------------------
    function OpenGenHelp(HelpNo, TxtText, txtID)
		    {
                    window.open("../../helps/HelpForm.aspx?HelpNo="+HelpNo+"&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&searchon=","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
	function currencyshownoshow()
		   {
		         var show;
		         if (document.Form1.chkrcat.checked == true)
		            {
    		           show = 1;
		            }
		         else
		            {
    		            show = 0;
		            }
		   }
	function Close()
			{
				window.close();
			}
	function pLoad()
			{
             InitJS('ProductOfferEntry', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
				if(<%=Iif(blnRefresh,1,0)%> == 1 && window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1.btnSearchGo != null) 
				    window.opener.document.Form1.btnSearchGo.click();

		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>

				if(<%=intCloseMe%>==1)	window.close();

                <%
	                If Not Page.IsPostBack Then
        	                Response.Write("   jsSetWindowPosition(940, screen.availHeight-20, true);" & vbNewLine)
	                End If
                %>
            }
    //----------------------------------------------------------------------------
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>

			<table cellpadding="1" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' style="height:26px">
					<td  align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;Product catalog</a></td>
					<td  align="right">
					    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
					</td>
				</tr>
				<tr style=""26%">
					<td style="height: 26px; white-space:nowrap" colspan='6' align='right' class="BorderBottom BorderRight">
                        <table cellpadding="0" cellspacing="2" width="100%" border="0">
                            <tr>
					            <td style="white-space:nowrap" align="right">
						            <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72'/>
						            <input type="submit" name="btnReady" id="btnReady" value="Ready" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72'/>
						            <input type="button" name="btnPublished" id="btnPublished" value="Published" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 63px; HEIGHT: 20px" tabindex='72'/>
						            <input type="submit" id="btnArchive" name="btnArchive" value="Archive" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
                                    <input type="button" id="btnRework" name="btnRework" value="Rework" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"/>
					            </td>
                            </tr>
					    </table>
					</td>
				</tr>
				<% If lblErrorMsg.Visible Then %>
				<tr>
					<td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom" style="height: 21px">
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
				</tr>
				<%end if%>    
			    <!--========== Catalog Header ==========================================================================-->
				<!-----Catalog Name, Vendor, & Cheack Box----------------------->
				<tr>
					<td style="width:16%" class="BorderLeft BorderRight BorderBottom questions" nowrap valign="middle">&nbsp;Catalog Name&nbsp;</td>
					<td style="width:16%; white-space:nowrap" class="BorderRight BorderBottom">
						    <%Response.Write("<input type='text' id='txtCatName' name='txtCatName' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value = '" & Replace(Trim(dtHdr.Rows(0).Item("CatgName")), "'", "&#39;") & "' style='width: 100%' TabIndex='2'/>")%>
					</td>
                    <td style="width:16%" class="BorderLeft BorderRight BorderBottom questions" nowrap valign="middle">&nbsp;Introduce by</td>
                    <td style="width:28%; white-space:nowrap" class="BorderRight BorderBottom">
                <%If intMode > 0 Then%>
                        <asp:dropdownlist id="cboIntro" runat="server" Height="22" Width="150px" Font-Size="X-Small" TabIndex="1"></asp:dropdownlist>
                <%Else%>
                        <%Response.Write("" & IIf(dtHdr.Rows(0).Item("SourceType") = 2, "Vendor", IIf(dtHdr.Rows(0).Item("SourceType") = 1, "Customer", "Self")) & "")%>
                <%End If%>                
                </td>
					<td style="width:2%;white-space:nowrap" class="BorderRight BorderBottom questions" valign="middle">&nbsp;Source</td>
					<td style="width:29%;white-space:nowrap" align='left' valign='top' class='BorderRight BorderBottom'>
                            <%
                                If dtItem.Rows.Count > 0 Then
                                    'Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "VEN1" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("SourceID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("VendorName") & "</a>&nbsp;")
                                    Response.Write("&nbsp;<a class='AncHomePage'>" & dtHdr.Rows(0).Item("VendorName") & "</a>&nbsp;")
                                    Response.Write("&nbsp;<a class='AncHomePage'>" & dtHdr.Rows(0).Item("VendorName") & "</a>&nbsp;")
                                    Response.Write("&nbsp;<a class='AncHomePage'>" & dtHdr.Rows(0).Item("VendorName") & "</a>&nbsp;")
                                Else
                                    Response.Write("<input id='txtVname' name='txtVname' type='text' maxLength='100' value='" & Replace(Trim(dtHdr.Rows(0).Item("VendorName")), "'", "&#39;") & "' readonly class='inputNoBorder' style='width:200px; cursor :pointer'>")
                                    Response.Write("<input type=hidden value='" & Trim(dtHdr.Rows(0).Item("SourceID")) & "' name='txtVendorID' id='txtVendorID' TabIndex='15'> ")
                                    If intMode > 0 And dtItem.Rows.Count <= 0 Then
                                        Response.Write("<IMG style='CURSOR: pointer' onclick='OpenSourceHelp(document.Form1.cboIntro.value," & Chr(34) & "txtVendorID" & Chr(34) & ", " & Chr(34) & "txtVname" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
                                    End If
                                    End If
					        %>
                    </td>
				</tr>
                    <!-----Start Date, End Date, & Cheack Box----------------------->
				<tr>
					<td  style="width:2%;white-space:nowrap" class="BorderRight BorderBottom questions" valign="middle">&nbsp;Start Date&nbsp;</td>
					<td style="width:28%" class="BorderRight BorderBottom">
						<%
						    Response.Write("<input id='txtStDate' name='txtStDate' type='text' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CatgStartDt"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' " & IIf(intMode > 0, "", " readOnly ") & " class='InputNoBorder' style='width:90px' TabIndex='3'>")
						    If intMode > 0 Then
						        Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtStDate','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
						    End If
						%>
					</td>
					<td  style="width:2%;white-space:nowrap" class="BorderRight BorderBottom questions" valign="middle">&nbsp;End Date&nbsp;</td>
					<td style="width:28%" class="BorderRight BorderBottom">
						<%
						    Response.Write("<input id='txtEndDate' name='txtEndDate' type='text' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CatgEndDt"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' " & IIf(intMode > 0, "", " readOnly ") & " class='InputNoBorder' style='width:90px' TabIndex='3'>")
						    If intMode > 0 Then
						        Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtEndDate','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
						    End If
						%>
					</td>
					<td  style="width:2%;white-space:nowrap" colspan='2' class="BorderRight BorderBottom questions" valign="middle">
					<%If Not (dtHdr.Rows(0).Item("ShowCurrency") = 0) Then
					        Response.Write("<input id='chkrcat' name='chkrcat' checked = 'true' type='checkbox' />")
					    Else
					        Response.Write("<input id='chkrcat' name='chkrcat'   type='checkbox' />")
					    End If%>&nbsp;
					Show Rate in Catalog&nbsp;</td>										
				</tr>
                    <!-----Currency, Mark Up, & ----------------------->
				<tr>
					<td style="width:2%" class="BorderRight BorderBottom" valign="middle">
					    &nbsp;<a href="javascript:CallForm('180', '')" class="questions">Currency</a>&nbsp;
					</td> 
				    <td style="width:38%" align="left" valign="middle" class="BorderRight BorderBottom questions">
				    <asp:dropdownlist  id="cboCurrency" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="26"></asp:dropdownlist>
				    <!--<asp:DropDownList id="cboCurrency1" runat="server"  Height="22" Width="100%" CssClass="questions" onchange='SetCurrConvCaption()' TabIndex="4"></asp:DropDownList>!-->
				        <%
				            If Not cboCurrency.Visible And cboCurrency.Items.Count > 0 Then
				                Response.Write("&nbsp;<span class='questions'>" & cboCurrency.SelectedItem.Text & "</span>&nbsp;")
				            ElseIf Not cboCurrency.Visible Then
				                Response.Write("&nbsp;")
				            End If
				        %>
				    </td>
			        <td style="width:2%;white-space:nowrap" class="BorderRight BorderBottom questions" valign="middle">&nbsp;Mark Up</td>
					<td style="width:18%;white-space:nowrap" class="BorderRight BorderBottom" align='left'>&nbsp;
						<%Response.Write("<input type='text' id='txtmarkup' name='txtmarkup' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & val(dtHdr.Rows(0).Item("MarkUp")) & "' style='width: 20%; text-align:center' TabIndex='2'/>")%>&nbsp;%&nbsp;
					</td>
                    <td  style="width:2%;white-space:nowrap" colspan='2' class="BorderRight BorderBottom questions" valign="middle">
				<%
				    If Not (dtHdr.Rows(0).Item("ShowVendor") = 0) Then
				            Response.Write("<input id='chkvcat' name='chkvcat' checked='true' type='checkbox' />")
				    Else
				            Response.Write("<input id='chkvcat' name='chkvcat' type='checkbox'/>")
				    End If
						%>&nbsp;Show Vendor in Catalog&nbsp;</td>                        
				</tr>
                <%--<tr class='yellow'><td align='center' valign='middle' colspan='4'>
                    <%
                        Dim blnCompliant as Boolean
                        If Val(strPOTypeID) < 20 Then
                            'blnCompliant = POFxn.IsVendorCompliant(dtHdr.Rows(0).Item("CustomerID"),dtHdr.Rows(0).Item("SourceID"))
                            'Response.Write("<a href='javascript:CallCompliance(" & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='" & Iif(blnCompliant,"questions","ErrorMessage Bold") & "'>")
			                Response.Write("Compliance: <span class='SmallCaps'>" & Iif(blnCompliant,"Pass","Fail") & "</span></a>")
			            End If
                    %>
                    </td></tr>--%>
				<tr><td class='NinePX' colspan='4'>&nbsp;</td></tr>
			</table>
			<!--===============================================================================================-->
			<!--============For Item Details=============================================================-->
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
		        <% 
                    ' -- Item Header --------------------------------------
		            If dtHdr.Rows(0).Item("pRowID") <> "" Then
		                Response.Write("<tr class='silver' style='height:22'>")
		                Response.Write("<td colspan='2' class='BorderLeftSilver BorderTopSilver BorderBottomWhite'>")
		                Response.Write("<a id='Items' name='Items' class='questions Bold SmallCaps'>Item Details</a>")
		                Response.Write("</td>")
		                Response.Write("<td colspan='8' align='right' class='BorderTopSilver BorderBottomWhite'>&nbsp;")
		                Response.Write("<a href='javascript:AddItem2Catalog(01)' class='AncHomePage XXSmall'>Add Style from Item Library</a>")
		                'Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
		                'Response.Write("<a href='javascript:AddItem2Catalog(02)' class='AncHomePage XXSmall'>Add Style from Under Development Library</a>")
		                Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
		                Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a>&nbsp;</td>")
		                Response.Write("</tr>")
		                Response.Write("<tr class='silver' style='height:22'>")
		                Response.Write("</tr>")
		                
		        %>
                <tr>
                   <td colspan="11">
                        <table class="MultiListItem" id="tblItem" onload="AddItemDetails()"   cellpadding="0" cellspacing="0" border="1" style="border-color:gray; width:100%"></table>
                   </td>
                </tr>
                <tr>
   		            <td colspan="11" align="right" class='BorderTop BorderRightSilver'>
		                <input type="submit" name="btnRemove" id="btnRemove" value="Delete" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" runat="server"/>&nbsp;
		            </td>
                </tr>
            </table>
           <%End If%> 
		    <!--======================End=========================================================================-->
			<!--===== PO Level Remarks ========================================================================-->
			<table cellpadding="1" cellspacing="0" width="100%" border="0">
			<tr>
            <%
                Response.Write("<td width='10%' colspan='2' nowrap align='left' valign='top' class='BorderTop BorderRight BorderBottom'>")
                Response.Write("<input type='radio' id='rdPublic' name='rdPublic' value='1' " & IIf(dtHdr.Rows(0).Item("pRowID") <> "", " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='javascript:SetRadioLabel(document.Form1.rdPublic[0], document.Form1.hdPublic)' TabIndex='125' />")
                Response.Write("<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdPublic[0], document.Form1.hdPublic)' />Public</a>&nbsp;&nbsp;")
	            Response.Write("<input type='radio' id='rdb2b' name='rdb2b' value='0' " & Iif(dtHdr.Rows(0).Item("pRowID")= "", " checked ","") & " " & Iif(intmode > 0, ""," disabled ") & " onclick='javascript:SetRadioLabel(document.Form1.rdb2b[1], document.Form1.hdb2b)' TabIndex='125' />")
                Response.Write("<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdb2b[1], document.Form1.hdb2b)' />B2B</a>&nbsp;&nbsp;")
                Response.Write("<input type='hidden' id='hdb2b' name='hdb2b' value='" & Format(dtHdr.Rows(0).Item("pRowID"), "0") & "' />")
                Response.Write("<input type='hidden' id='hdFrt' name='hdFrt' value='" & Format(dtHdr.Rows(0).Item("pRowID"), "0") & "' />")
                Response.Write("&nbsp;</td>")
			%>
                <td width='10%' colspan='2' nowrap align='left' valign='top' class='BorderTop BorderRight BorderBottom'>
                </td> 
            <%
                'Response.Write("<span id='spnAssoType' name='spnAssoType' style='display: " & IIf(dtHdr.Rows(0).Item("pRowiD") <> "" , "", "none") & "'>")
                'Response.Write("<input type='checkbox' name='chkAllUsers0' id='chkAllUsers0' value='1' " & IIf(dtHdr.Rows(0).Item("pRowiD") <>"", " checked ", "") & " />")
            %>
			</tr>
			    <tr class="silver" style="height:22">
				    <td style="white-space:nowrap" align="left" colspan="5">
				        <a id="A1" class="questions Bold SmallCaps" href="#Top">Catalog &nbsp;Remarks</a>
			   	    </td>
				    <td align="right" valign="middle">&nbsp;&nbsp;<a href="#Top" class="AncHomePage XXSmall">Top</a>&nbsp;</td>
			    </tr>
				<tr>
					<td colspan="6" class="BorderLeft BorderRight BorderBottom" style="width:100%" valign="Top">
					     <textarea id='txtCatRemarks' name='txtCatRemarks' tabindex='89' rows='5' class='inputNoBorder questions' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' <%=iif(intMode > 0, "", "readonly")%>><%=dtHdr.Rows(0).Item("CatRemarks")%></textarea>
					</td>
				</tr>
			</table>
			<!--===============================================================================================-->
		   	<table cellpadding="0" cellspacing="0" width="100%" border="0">
				<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>
				<tr>
					<td class="BorderPageBottom silver XXSmall Italic" style="height:20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					<td class="BorderPageBottom silver XXSmall Italic" align="right">
						<%Response.write("All dates are in " & Iif(intDtFormat=2,"MM/dd/yyyy","dd/MM/yyyy") & " Format&nbsp;</font> ")%>
					</td>
				</tr>
			</table>
			<input type="hidden" name="hdStatus" id="hdStatus"/>
			<input type="hidden" id="hdUPCValid" name="hdUPCValid" value=''/>
            <input name='hdShipTermDays' id='hdShipTermDays' type="hidden" value='"<%=strShipTermDays%>"'/>&nbsp; &nbsp; &nbsp; &nbsp; &nbsp;
            <input type="hidden" name="hdColorRemarks" id="hdColorRemarks" value=""/>
			<input id="hdSetItem" style="WIDTH: 0px; HEIGHT: 0px" onfocus="CallItemDtlForm()" type="text" name="hdSetItem"/>
            <input type="hidden" style="WIDTH: 0px; HEIGHT: 0px" name="hdSetColorID" id="hdSetColorID"/>
            <input type="hidden" id="hdSaveItem" name="hdSaveItem" value='' />
            <input type="hidden" id="hdSaveUser" name="hdSaveUser" value='' />
            <input type="hidden" id="hdCancelReason" name="hdCancelReason" value="" />
		    <!-- ----------------------------------------------------------------------- -->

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