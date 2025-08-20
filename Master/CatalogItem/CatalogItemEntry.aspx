<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.CatalogItemEntry" CodeFile="CatalogItemEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCatalogItemEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
    <%--<title>"<%=Trim(dtHdr.Rows(0).Item("ProdDescr"))%>" & "Details"</title>--%>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">  

    //======================== Item Color ============================================
	    function SRImageEntry(imgRowID)
            {
                alert(imgRowID);
                var iMode = 1;
	            window.open("ImageEntry.aspx?OptionID=<%=strOptionID%>&ImageRowID="+imgRowID+"&SRID=<%=strpRowID%>&Mode=<%=intMode%>");  //,"Image","toolbars=no, scrollbars=no, status, width=450, height=150");
            }
	    function LoadItemColor()
	        {
	          <%
                    response.write("tblItemColor.heading = 'Sr No.|Colour Name|Image|Remove';")
                    DisplayItemColorHTC()
              %>
	        }
	    function AddItemColor(jCalledFrom)
	        {
	            <%
                    Response.Write("tblItemColor.addItem('|||0','New' + tblItemColor.records, 2, 1);" & vbNewLine)
                %>
                if(jCalledFrom > 0)
                    {
                         var obj = document.Form1.txtSLColor;
	    	        }
	        }
    //======================== Color Working ==========================================
        function OpenColorHelp(jIdx)
		    {
			    if(document.Form1.txtSLColor == null) return;

			    var txtID='', txtText='';
			    if(document.Form1.txtSLColor.length == null)
			            {
		                    txtText = "txtSLColor2";
		                    txtID = "hdSLColorID";
			            }
			        else
			            {
			                txtText = "txtSLColor2["+jIdx+"]";
			                txtID = "hdSLColorID["+jIdx+"]";
			            }
			    OpenGenHelp('252', txtText, txtID);
		    }
        function checkColorSelected(jIdx)
	        {
	    		if(document.Form1.txtSLColor == null) return;
	    		
	    		if(document.Form1.txtSLColor.length == null)
	    		        {
	    		            obj = document.Form1.txtSLColor;
	    		            obj2 = document.Form1.txtSLColor2;
	    		        }
	    		    else
	    		        {
	    		            obj = document.Form1.txtSLColor[jIdx];
	    		            obj2 = document.Form1.txtSLColor2[jIdx];
	    		        }
	            if(IsBlank(obj2.value)) return;
	            obj.value = obj2.value;
	            obj2.value = '';
	            obj.style.color = '';
	        }
        function ColorFed(jIdx)
            {
	    		if(document.Form1.txtSLColor == null) return;
	    		if(document.Form1.txtSLColor.length == null)
	    		        {
	    		            objID = document.Form1.hdSLColorID;
	    		            objDs = document.Form1.txtSLColor;
	    		        }
	    		    else
	    		        {
	    		            objID = document.Form1.hdSLColorID[jIdx];
	    		            objDs = document.Form1.txtSLColor[jIdx];
	    		        }
                var jColorString='';
                jColorString = CatalogItemEntry.GetColorID(objDs.value,"").value; 
                arrColor = jColorString.split('|!|');
                if(arrColor.length > 1)
                    {
                       if(!IsBlank(arrColor[1])) objDs.value = arrColor[0];
                        objID.value = arrColor[1];
	                    objDs.style.color = ( IsBlank(arrColor[1]) ? 'red' : '');
                    }
            }
    //=================== End - Color Working =========================================

   //======================== Save Item ==============================================
	function CallSubmit()
		    {
			if(IsBlank(document.Form1.txtItemNo.value) )
			    {
				    alert('Please specify SKU No');
				    document.Form1.txtItemNo.focus();
				    return false;
			    }
			if(IsBlank(document.Form1.txtSourceID.value) )
			    {
				    alert('Please specify Source');
				    document.Form1.txtSource.focus();
				    return false;
			    }
			if(IsBlank(document.Form1.txtStyleDescr.value) )
			    {
				    alert('Please specify Description');
				    document.Form1.txtStyleDescr.focus();
				    return false;
			    }
			if(IsBlank(document.Form1.txtStyleDescr.value) )
			    {
				    alert('Please specify Description');
				    document.Form1.txtStyleDescr.focus();
				    return false;
			    }
			  <%if strpRowID <> "" then %>
                if(!SaveItemColor()) return ;
			  <% End if  %>
               if(document.Form1.btnUpdate != null)
                    document.Form1.btnUpdate.click();
	            return;
		    }
    function SaveItemColor()
		    {
		        var i, str='', jFldSep='|', jColorSizeStringAll='', jColorSizeString='', jMsg, obj;

	    		if(document.Form1.txtSLColor.length == null)
    		        {
                         str = document.Form1.hdCpRowID.value;
                         str += jFldSep;
                         if(document.Form1.txtSLColor != null)
                            str += document.Form1.txtSLColor.value;
                         str += jFldSep;
                         if(document.Form1.hdSLColorID != null)
                            str += document.Form1.hdSLColorID.value;
                         str += jFldSep;
                         if(document.Form1.inpfileupHtc != null)
                            str += document.Form1.inpfileupHtc.value;
                                                        
                         str += jFldSep;
    		        }
    		    else
    		        {
    		            for(i=0;i<document.Form1.txtSLColor.length;i++)
    		                {
                                 str += ((str=='') ? "" : "~") + document.Form1.hdCpRowID[i].value;
                                 str += jFldSep;
                                 if(document.Form1.txtSLColor != null && document.Form1.txtSLColor.length != null)
                                    str += document.Form1.txtSLColor[i].value;
                                 str += jFldSep;
                                 if(document.Form1.hdSLColorID != null && document.Form1.hdSLColorID.length != null)
                                    str += document.Form1.hdSLColorID[i].value;
                                 str += jFldSep;
                                 if(document.Form1.inpfileupHtc != null)
                                    str += document.Form1.inpfileupHtc[i].value;
    		                }
    		        }
		            document.Form1.hdItemColor.value = str; 
		    	    return false;
		   }
        //=================== End - Item Color============================================

        //=================== End - Save ==================================================
		function weight()
		        {
	                 if(document.Form1.rdOPWt[0].checked)
		                document.Form1.weightunit.value=0;
		            else 
		                document.Form1.weightunit.value=1;
                }
	    function SelectSizeCboValue(objCboValue, objhd)
	        {
	            objhd.value = objCboValue;
	        }

//    //========================= Open Masters / Help ===================================
//        function CallSKUCount(jRepID)
//            {
//                var jStr=''
//                switch (jRepID) {
//                    case '016':                 // Sample Listing
//                                jStr = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtToHtml.aspx"
//                                    +"?ParamInfo=016&OptionID=401036000&CommunityID="
//                                    +"&setDefValue=016||||||||||||||||||||||||0|9|0||||||||||||||||||||||||||||||||||||||||||||||||||||||<%=strpRowID%>||||||||||||||||||"
//                                    +"&SetText=||||||||||||||||||||||&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=1"
//                                break;
//                    case '017':                 // PO Listing
//                                jStr = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtToHtml.aspx"
//                                    +"?ParamInfo=017&OptionID=401031000&CommunityID="
//                                    +"&setDefValue=017|||||||||||||||||||||||0|0||99|0|0||||||||||||||||||||||||||||||||||||||||||||||||||||<%=strpRowID%>|||||||||||||||||||||||"
//                                    +"&SetText=||||||||||||||||||||||&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=1"
//                                break;
//                    case '120':                 // Quality Inspection Listing
//                                jStr = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtToHtml.aspx"
//                                    +"?ParamInfo=120&OptionID=401042000&CommunityID="
//                                    +"&setDefValue=120||||||||||||||||||||||||0|SYS0000003|996||||||||||||||||||||||||||||||||||||||||||||||||||||||<%=strpRowID%>||||||||||||||"
//                                    +"&SetText=||||||||||||||||||||||&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=1"
//                                break;
//                    case '021':                 // Invoice Listing
//                                jStr = "<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/DtToHtml.aspx"
//                                    +"?ParamInfo=021&OptionID=401051000&CommunityID="
//                                    +"&setDefValue= 021||||||||||||||||||||||||0|0||||0|0||||||||||||||||||||||||||||||||||||||||||||||||||<%=strpRowID%>|||||||"
//                                    +"&SetText=||||||||||||||||||||||&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=1"
//                                break;
//                }
//                if(!IsBlank(jStr)) window.open(jStr);
//            }
        function OpenMaterialHelp()
		    {
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/helps/MaterialHelpList.aspx?IdField=hdBMatID&TextField=hdBMat&CatgID=02&SelectCatgID="+document.Form1.hdTnaTemp.value+"&CallingRef=<%=strOptionID%>|<%=strpRowID%>")
		    }
		function BaseHelp()
            {
            
			    var ItemID = document.Form1.hdBMatID.value;
			    var arrItem = ItemID.split("|");
			    document.Form1.hdBMatID.value =  arrItem[0];
			    document.Form1.hdTnaTemp.value =  arrItem[1];
            }
        function OpenTna()
            {
               var pRowID = document.Form1.hdTnaID.value;
		       window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&intmode=2&pRowID="+pRowID+"","_blank","toolbar=no,scrollbars, status=no, width=900, height=500");
            }
	    function OpenTnaHelp()
		    {
			    var TxtText;
			    var txtID;
			    var hdBase;
			    TxtText="hdTna";
			    txtID="hdTnaID";
			    hdBase = document.Form1.hdTnaTemp.value; 
			    if(IsBlank(hdBase))
			        {
			            alert('Select the Base Material');
			            return;
			        }
		        window.open("../../helps/HelpForm.aspx?HelpNo=229&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&searchon=Tna.BaseMat='"+ hdBase +"' ","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
        function OpenGenHelp(HelpNo, TxtText, txtID)
		    {
			    window.open("../../helps/HelpForm.aspx?HelpNo="+HelpNo+"&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&searchon=","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
    	function EditGenDef(jGenID,jMainID)
			{
				switch (jGenID) {
				    case 'MM' :     // Material Master
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/MaterialMaster/MaterialNavDtl.aspx?OptionID=301068000&intmode=2");
            				break;
				    case 'TA' :     // T n A Master
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Tna/TnaNav.aspx?OptionID=301064000&intmode=2");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jMainID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
			}
		function CallHistory()
			    {
			     window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/ColorHistory.aspx?OptionID=<%=strOptionID%>&AssoID=<%=strpRowID%>&AssoType=11&type=CH","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
			    }
		function MyShowCalendar(txtFld,jIdx)
		    {
			    if (tblRateList.records < 1) return;
			    txtFld = txtFld + ( (tblRateList.records>1) ? '['+(jIdx-1)+']' : '');
			    ShowCalendar('D',txtFld,'../../Helps/');
		    }


//    //---Calling More Details, Comments, Mandatory Enclosures & Enclosures---    
//        function CallSubItemEntry(jRowID)
//            {
//	            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=");  //,"_blank","toolbar=no, status=yes, scrollbars");
//            }
//        function CallSampling()
//            {
//				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Sampling/SmplNav.aspx?OptionID=301006000&mode=&RefID=&DtlID=&ItemID=<%=strpRowID%>");
//            }
//        function CallMoreDetails()
//            {
//                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/UDPs/UDPEntry.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=11&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"),2) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
//            }
//        function CallComments()
//            {
//                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=11&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"),2) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
//            }
//        function CallMandEnclosures()
//            {
//                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/MandatoryEnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=11&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"),2) %>&Mode=<%=intmode%>&IsMandatory=1&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
//            }
//        function CallEnclosures()
//            {
//                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Enclosures/EnclNav.aspx?OptionID=<%=strOptionID%>&ContextID=<%=strpRowID%>&ContextType=11&ContextString=<%=FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"),2) %>&Mode=<%=intmode%>&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
//            } 
        //-----------------------------------------------------------------    
    //=================================================================================


	function Back()
		{
			if(document.Form1.btnbck.value != 'Home') window.close();
					else parent.location="<%=CommonFxn.GMainPage%>";
		}

	function pload()
		{
			if(window.opener == null) document.Form1.btnbck.value = 'Home';
				else document.Form1.btnbck.value = 'Exit';

				if(<%=intSaveSuccess%> == 1  && window.opener != null && window.opener.document.Form1 != null)
					{
					    <%
                            Dim arrReturnField(), strReturnValue As String
                            arrReturnField = Split(strReturnField,"!~|")
                            If arrReturnField.Length < 2 Then ReDim Preserve arrReturnField(1)
                            If Trim(arrReturnField(0)) <> "" Then
					            Response.Write("if(window.opener.document.Form1." & arrReturnField(0) & " != null)" & vbnewline)
					            Response.Write("window.opener.document.Form1." & arrReturnField(0) & ".value='" & strpRowID & "|0';" & vbnewline)
					        End if
                            If Trim(arrReturnField(1)) <> "" Then
                                strReturnValue = Replace(Replace(Replace(FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                                    & "|" & Replace(Replace(Replace(FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                                    & "~" & Replace(Replace(Replace(Replace(Replace(dtHdr.Rows(0).Item("ItemDescr"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                                    & "~1~" & dtHdr.Rows(0).Item("pRowID") _
                                    & "~" & dtHdr.Rows(0).Item("IsColor")
					            Response.Write("if(window.opener.document.Form1." & arrReturnField(1) & " != null) {" & vbnewline)
					            Response.Write("window.opener.document.Form1." & arrReturnField(1) & ".value='" &strReturnValue & "';" & vbnewline)
					            Response.Write("window.opener.document.Form1." & arrReturnField(1) & ".focus();" & vbnewline)
					            Response.Write("}" & vbnewline)
					        End if
					    %>
						if(window.opener.document.Form1.hdLoadStyleID != null)
						    {
								window.opener.document.Form1.hdLoadStyleID.value = "<%=strpRowID%>";
						    }
						
						if(window.opener.document.Form1.btnPageGo != null && <%=intSaveSuccess%> == 7)
								{
									window.opener.document.Form1.btnPageGo.click();
								}
							else
								{
									if(window.opener.document.Form1.btnSearchGo != null)
										{
											window.opener.document.Form1.btnSearchGo.click();
										}
								}
					}
				<%
					If intSaveSuccess = 7 Then Response.Write("window.close();" & vbnewline)
					''Response.Write("document.Form1." & Iif(Trim(strpRowID) = "","txtStyle","txtStyleDescr") & ".focus();" & vbnewline)
				%>

				<%
                    If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(960, screen.availHeight - 20, true); " & vbNewLine)
                    End If
				%>
		}

</script>
    </div>
		<form id="Form1" method="post" runat="server">
            <table cellspacing="0" cellpadding="2" width="100%" border="0">
            
			    <tr class="GroupHead" style="height:22">
				    <td style="white-space:nowrap" align="left" colspan='5'><a id="Top">&nbsp;<%=Trim(dtHdr.Rows(0).Item("ProdDescr"))%>&nbsp;<%=iif(isSet<>0,"Set","")%>&nbsp;Details</a>&nbsp;</td>
				    <td style="white-space:nowrap"  align="right">
					    <input id="btnbck" name="btnbck" class='inputTopButton' onclick="javascript:Back()" type="button" value="Exit" TabIndex='76' />&nbsp;
				    </td>
			    </tr>
    		    <tr>
					<td align="left" valign="top" colspan="4" class="BorderLeft AncHomePage">&nbsp;
				        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
					</td>
				    <td style="white-space:nowrap"  align="right" colspan="2" class="BorderRight">
					    <input id="btnUpdate" name="btnUpdate" class="inputButtonBorder XXSmall" type= "submit" value="Update" runat="server" tabindex='71' />
					    <input type="submit" id="btnCopy" class="inputButtonBorder XXSmall" value='Save As' runat='server' name="BtnCopy" />
					    <input type="submit" id="btnApprove" class="inputButtonBorder XXSmall" value='Approve' runat='server' name="btnApprove" />
					    <input type="submit" id="btnRework" class="inputButtonBorder XXSmall" value='Rework' runat='server' name="btnRework" />
				    </td>
    		    </tr>
                <!--=== Style Header ===========================================================================->
                <!------- Item No., Product, & Image Upload button --------------------->
                <tr>
			        <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderLeft BorderTop BorderRight BorderBottom'>&nbsp;Code&nbsp;</td>
			        <td style="width:29%" align='left' valign='top' class='BorderTop BorderRight BorderBottom'>
				        <%
				            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
				                Response.Write("<input id='txtItemNo' name='txtItemNo' type='text' style='width:100%' maxlength='50' value='" & Trim(dtHdr.Rows(0).Item("ItemNo")) & "' " & IIf(dtHdr.Rows(0).Item("Status") = 3, " readonly ", "") & " class='inputNoBorder' TabIndex='1'>")
				            Else
				                Response.Write("<input id='txtItemNo' name='txtItemNo' type='text' style='width:100%' maxlength='50' value='" & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")) & "' " & IIf(dtHdr.Rows(0).Item("Status") = 3, " readonly ", "") & " class='inputNoBorder' TabIndex='1'>")
				            End If
				        %>
			        </td>
			        <td style="width:1%" align='left' valign='top' class='BorderTop BorderRight BorderBottom'>
				        <%="&nbsp;<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "035" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Product</a>&nbsp;"%>
   				     </td>
			        <td style="width:29%" align='left' valign='top' class='BorderTop BorderRight BorderBottom'>
			            <%=Trim(dtHdr.Rows(0).Item("ProdDescr")) & "&nbsp;"%> 
			        </td>
			        <td style="width:1%" align='left' valign='top' class='BorderTop BorderRight BorderBottom'>&nbsp;Image&nbsp;</td>
			        <td style="width:39%" align='left' valign='top' class='BorderTop BorderRight BorderBottom'>
	                    <%If intMode > 0 Then%> 
	                            <input id="inpfileup" type="file" runat="server" name="inpfileup"  class="inputButtonBorder XXSmall" style="width:100%; height: 20px" />
		                 <%Else%>
		                        &nbsp;
		                <%End If%>
		            </td>			    
    		    </tr>
                <!------- Category, Sub Category, & Image --------------------->
                <tr>
                    <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderLeft BorderRight BorderBottom'>
			            <%="&nbsp;<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "015" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Category</a>&nbsp;"%> 
                    </td>
			        <td style="white-space:nowrap; width:29%"  align='left' valign='top' class='BorderRight BorderBottom'>
		                <%=Trim(dtHdr.Rows(0).Item("CatgDescr")) & "&nbsp;"%> 
		            </td> 
			        <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderRight BorderBottom'>
                        <%="&nbsp;<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "020" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Sub Category</a>&nbsp;"%>
			        </td>
			        <td style="white-space:nowrap; width:29%"  align='left' valign='top' class='BorderRight BorderBottom'>
		                <%=Trim(dtHdr.Rows(0).Item("SubCatgDescr")) & "&nbsp;"%>
		            </td>
                    <%
                        Response.Write("<td rowspan='" & (4 + IIf(IsSize > 0, 1, 0) + IIf(IsSet = 0, 1, 0)) & "' colspan='2' width='40%' align='center' valign='center' class='BorderRight'>")

                        Dim strValue As String

                        If Trim(strImageFileName) <> "" Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                                         & "CatalogImages\" & Trim(dtHdr.Rows(0).Item("ImageName"))

                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                   "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                                   "&Width=180&Height=150"

                            Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' onclick='window.open(" & Chr(34) & strImageFileName & Chr(34) & ")' style='cursor:pointer'>")
                        Else
                            Response.Write("&nbsp;")
                        End If
			            Response.Write("</td>")		        
                    %>
                </tr>
                <!------- Source by & Code ---------------->
                <tr>
			        <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderLeft BorderRight BorderBottom'>&nbsp;Source By&nbsp;</td>
		            <td style="white-space:nowrap; width:29%"  align='left' valign='top' class='BorderRight BorderBottom'>
                        <%
                            Response.Write("<input id='txtSource' name='txtSource' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("SourceName"), "'", "&#39;") & "' readonly class='inputNoBorder' style='width:160px; cursor :pointer'>")
                            Response.Write("<input type=hidden value='" & dtHdr.Rows(0).Item("SourceID") & "' id='txtSourceID' name='txtSourceID' TabIndex='15' > ")
				            If intMode <> 0 Then
                                Response.Write("<IMG style='CURSOR: pointer' onclick='OpenGenHelp(" & Chr(34) & "947" & Chr(34) & ", " & Chr(34) & "txtSource" & Chr(34) & ", " & Chr(34) & "txtSourceID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
				            End If
					    %>
                     </td>
		            <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderBottom'>&nbsp;
		                <%If dtHdr.Rows.Count > 0 And strpRowID <> "" Then%>
                            <%If dtHdr.Rows(0).Item("SourceAssoType") = "01" Then%>
                                <small>Buyer</small>
                            <%Else %>
		                        <small>Exporter</small>
		                    <%End If%>
                        <%End If%>
		            </td>
		            <td style="white-space:nowrap; width:29%"  align='left' valign='top' class='BorderRight BorderBottom'>&nbsp;</td>
                </tr>
                <!------- Item Description ------------------------------->
	            <tr>
			        <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderLeft BorderRight BorderBottom'>&nbsp;Description<sup>*</sup>&nbsp;</td>
			        <td colspan='3' style="white-space:nowrap; width:59%" align='left' valign='top' class='BorderRight BorderBottom'>
		    	        <textarea id='txtStyleDescr' name='txtStyleDescr' rows='6' class='inputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,255)' <%=iif(dtHdr.Rows(0).Item("Status") = 3," readOnly ", "")%>><%=dtHdr.Rows(0).Item("ItemDescr")%></textarea>
		            </td>
	            </tr>
                <!------- Base Material & Production Route ------------------->
                <%If isSet = 0 Then %>
                    <tr>
			        <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderLeft BorderRight BorderBottom'>
			                <%="&nbsp;<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "MM" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Base Material</a>&nbsp;"%>
                        </td>
			            <td style="white-space:nowrap; width:29%"  align='left' valign='top' class='BorderRight BorderBottom'>
					        <%
					            Response.Write("<input id='hdBMat' name='hdBMat' type='text' value='" & Replace(dtHdr.Rows(0).Item("BaseMatDescr"), "'", "&#39;") & "' readonly class='inputNoBorder' style='width:120px'  onfocus='BaseHelp()'>")
					            Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("BaseMatID") & "' id='hdBMatID' name='hdBMatID'>")
					            Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("BaseMat") & "' id='hdTnaTemp' name='hdTnaTemp'>")
				                If intMode <> 0 Then
					                Response.Write("<IMG style='CURSOR: pointer' onclick='OpenMaterialHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
				                End If
					        %>
				        </td>
				        <td style="white-space:nowrap"  class="BorderLeft BorderRight BorderBottom">
    			            <%="&nbsp;<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "130" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Composition</a>&nbsp;"%> 
                        </td>
			        <td style="white-space:nowrap; width:29%"  align='left' valign='top' class='BorderRight BorderBottom'>
					    <%
					        Response.Write("<input id='hdCompos' name='hdCompos' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("CompDescr"), "'", "&#39;")& "' readonly class='inputNoBorder' style='width:120px' >")
					        Response.Write("<input type='hidden' value='" & dtHdr.Rows(0).Item("ComposID") & "' id='hdComposID' name='hdComposID'>")
				            If intMode <> 0 Then
					            Response.Write("<IMG style='CURSOR: pointer' onclick='OpenGenHelp(" & Chr(34) & "237" & Chr(34) & ", " & Chr(34) & "hdCompos" & Chr(34) & ", " & Chr(34) & "hdComposID" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25'>")
				            End If
					    %>
				    </td>
	                </tr>
		        <%End If%>
                <!------- Composition & Quota Category ------------------->
              <%--  <tr>
			        <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderRight BorderBottom'>&nbsp;</td>
			        <td style="white-space:nowrap; width:29%"  align='left' valign='top' class='BorderRight BorderBottom'>&nbsp;</td>
	            <%'Else%>
			            <td colspan='2' style="width:40%"  class='BorderRight BorderBottom'>&nbsp;</td>
					<%'End If %>
	            </tr>--%>
	            <!------- Unit & Item Color ------------->
                <tr>
                    <td style="white-space:nowrap; width:1%"  align='left' valign='middle' class='BorderLeft BorderRight'>
			            <%="&nbsp;<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "050" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Unit</a>&nbsp;"%> 
                    </td>
			        <td style="white-space:nowrap; width:29%"  align='left' valign='middle' class='BorderRight'>
		                <asp:dropdownlist id='cboUnit' runat='server' Height='19px' Width='100%' Font-Size='x-small'></asp:dropdownlist>
				    </td>
				    <%If Trim(strpRowID) <> "" And IsFGStock > 0 And (IsColor + IsSize) = 0 And IsSet = 0 And blnViewStockLevel Then%>
			            <td style="white-space:nowrap"  align='left' valign='middle' class="BorderRight">&nbsp;Stock Level<sup>&nbsp;MIN</sup>&nbsp;</td>
			            <td style="white-space:nowrap; width:29%"  align='left' valign='middle' class='BorderRight'>
					        <%
					            'Response.Write("<input type='text' id='txtItemMinStock' name='txtItemMinStock' maxLength='10' style='text-align:right' " & IIf(blnEditStockLevel, "onblur='checkNumeric(this,0)'", " readonly ") & " value='" & Format(dtHdr.Rows(0).Item("MinStock"), "##0.##") & "'  class='inputNoBorder' style='width:90%' />")
					            'Response.Write("<input type='hidden' id='txtItemStockRowID' name='txtItemStockRowID' value='" & Trim(dtHdr.Rows(0).Item("MinStockRowID")) & "' />")
					        %>
					    </td>
					<%Else %>
					    <td colspan='2' width='30%' align='center' valign='middle' class='BorderRight'>&nbsp;</td>
					<%End If %>
		            <td colspan='2' width='40%' align='center' valign='middle' class='BorderRight'>
		                &nbsp;<input id='btnRemImage' name='btnRemImage' class='inputButtonBorder XXSmall' type= 'submit' value='Remove Image' runat='server' style="height:20px; width :100px " tabindex='71' />&nbsp;
                    </td>
	            </tr>	 
	       <!------- CBM, Weight, & Alert level ------------------->
                <tr>
                    <td style="white-space:nowrap; width:1%"  align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom'>
                        &nbsp;Weight&nbsp;</td>
			        <td style="white-space:nowrap; width:29%"  align='left' valign='middle' class='BorderRight BorderTop BorderBottom'>
					    <%
					        Response.Write("<input style='text-align:right' id='txtweight' name='txtweight' type='text' maxLength='10' " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " value='" & Format(dtHdr.Rows(0).Item("weight"), "##0.##") & "'  class='inputNoBorder' style='width:100px' />")
					        Response.Write("&nbsp;&nbsp;<input type=radio id='rdOPwt' style='width:10px' value='0' name='rdOPWt' " & IIf(dtHdr.Rows(0).Item("weightunit") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='weight()' TabIndex='53' /><small>Kgs</small>&nbsp;")
    			            Response.Write("<Input type=radio id='rdOPwt' style='width:10px' value'1' name='rdOPWt' " & IIf(dtHdr.Rows(0).Item("weightunit") <> 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='weight()' TabIndex='54' /><small>Lbs</small>")
                            Response.Write("<input type='hidden' id='weightunit' name='weightunit' value='" & val(dthdr.Rows(0).item("weightunit")) &" ' >") 
				        %>
				    </td>
			        <td style="white-space:nowrap"  align='left' valign='middle' class="BorderRight BorderTop BorderBottom">&nbsp;CBM&nbsp;</td>
			        <td style="white-space:nowrap; width:29%"  align='left' valign='middle' class='BorderRight BorderTop BorderBottom'>
					    <%
					        Response.Write("<input style='text-align:right' id='txtCBM' name='txtCBM' type='text' maxLength='10' " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " value='" & Format(dtHdr.Rows(0).Item("cbm"), "##0.##")& "'  class='inputNoBorder' style='width:100%' >")
					    %>
					</td>
                </tr>		
	            <!------- Price & Item Date level ------------------->
	            <tr>
	            <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderRight BorderBottom'>&nbsp;Price&nbsp;</td>
			    <td style="white-space:nowrap; width:29%"  align='left' valign='top' class='BorderRight BorderBottom'>
				    <%
				        Response.Write("<input style='text-align:right' id='txtPRC' name='txtPRC' type='text' maxLength='10' " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " value='" & Format(dtHdr.Rows(0).Item("ItemPrice"), "##0.##") & "'  class='inputNoBorder' style='width:100%' >")
					%>
                </td>
				<td style="white-space:nowrap"  align='left' valign='middle' class="BorderRight BorderTop BorderBottom">&nbsp;Item Date&nbsp;</td>
	    	    <td style="width:38%" class="BorderRight BorderBottom">
	    	        <%
	    	            Response.Write("<input id='txtItemdate' name='txtItemdate' type='text' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ItemDate"), intDtFormat) & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:90px' TabIndex='3'>")
	    	            If intMode > 0 Then
	    	                Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtItemdate','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
	    	            End If
	    	        %>
	    	    </td>
	            </tr>
	            <!------- Retention Days & Lead Days -------------------> 
	            <tr>
	            <td style="white-space:nowrap"  align='left' valign='middle' class="BorderRight BorderTop BorderBottom">&nbsp;Retention Days&nbsp;</td>
			    <td style="white-space:nowrap; width:29%"  align='left' valign='middle' class='BorderRight BorderTop BorderBottom'>
					    <%
					        Response.Write("<input style='text-align:right' id='txtRet' name='txtRet' type='text' maxLength='10' " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " value='" & Format(dtHdr.Rows(0).Item("RetentionDays"), "##0.##") & "'  class='inputNoBorder' style='width:100%' >")
					    %>
				</td>
				<td style="white-space:nowrap"  align='left' valign='middle' class="BorderRight BorderTop BorderBottom">&nbsp;Lead Days&nbsp;</td>
			    <td style="white-space:nowrap; width:29%"  align='left' valign='middle' class='BorderRight BorderTop BorderBottom'>
					    <%
					        Response.Write("<input style='text-align:right' id='txtLdDays' name='txtLdDays' type='text' maxLength='10' " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readonly ") & " value='" & Format(dtHdr.Rows(0).Item("LeadDays"), "##0.##") & "'  class='inputNoBorder' style='width:100%' >")
					    %>
					</td>
	            </tr>
	            <!------- Item Remarks ------------------->
	            <tr>
	             <td style="white-space:nowrap; width:1%"  align='left' valign='top' class='BorderLeft BorderRight BorderBottom'>&nbsp;Item Remarks&nbsp;</td>
			        <td colspan='3' style="white-space:nowrap;width:59%"  align='left' valign='top' class='BorderRight BorderBottom'>
		    	        <textarea id='Textarea2' name='txtItemRemarks' rows='6' class='inputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,255)' <%=iif(dtHdr.Rows(0).Item("Status") = 3," readOnly ", "")%>><%=dtHdr.Rows(0).Item("ItemRemarks")%></textarea>
		            </td>
	            </tr>
	        </table>
	            <!--============Item Details=============================================================-->
			<table cellspacing="0" cellpadding="1" width="80%" border="0">
                <%
                    ' -- Item Header --------------------------------------
                    Response.Write("<tr class='silver' height='22'>")
                    Response.Write("<td colspan='1' class='BorderLeftSilver BorderTopSilver BorderBottomWhite'>")
                    Response.Write("<a id='Items' name='Items' class='questions Bold SmallCaps'>&nbsp;Item Details</a>")
                    Response.Write("</td>")
                    Response.Write("<td colspan='1' align='right' class='BorderTopSilver BorderBottomWhite'>&nbsp;")
                    Response.Write("<a href='javascript:AddItemColor(2)' class='AncHomePage XXSmall'>Add</a>")
                    Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                    Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a>&nbsp;</td>")
                    Response.Write("</tr>")
                %>
                <tr>
                   <td colspan="2">
                        <table class="MultiListBoxItemColor" name="tblItemColor" id="tblItemColor" onload="LoadItemColor()" width="100%"  align="center" cellpadding="0" cellspacing="0" border="1" style="border-color:gray"></table>
                   
                   </td>                   
                </tr>
                <tr>
                <td colspan="4" align="right" width="80%" class='BorderTop BorderRightSilver'>
		               <input type="submit" name="btnRemove" id="btnRemove" value="Delete" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" runat="server"/>
		                &nbsp; 
		            </td>
		            </tr>
            </table>
            <!--=== Item Color & Rate List ===============================================================-->
		    <% 
		        ' ------- Style Footer -----------------------------------
		        
		        Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
		        
                Response.Write("<tr>")
		        Response.Write("<td colspan='5' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td>")
		        Response.Write("<td style='white-space:nowrap' align='Right' class='BorderPageBottom silver XXSmall' height='20'>&nbsp;<a class='ancHomePage' href='#Top'>Top</a></td>")
		        Response.Write("</tr>")
		        Response.Write("<tr>")
		        Response.Write("<td colspan='6'>")
		        Response.Write("<input type='hidden' id='hdDtlID' name='hdDtlID' />")
		        Response.Write("<input type='hidden' name='hdItemID' id='hdItemID' />")
		        Response.Write("<input type='hidden' name='hdSave' id='hdSave' />")
		        Response.Write("<input type='hidden' name='hdMatID' id='hdMatID' />")
		        Response.Write("<input type='text' style='WIDTH: 0px; HEIGHT: 0px' name='hdItem' id='hdItem' onfocus='ValidateItem()' />")
		        Response.Write("<input type='hidden' id='hdStyleRowID' name='hdStyleRowID' value='" & strpRowID & "' />")
		        Response.Write("<input type='hidden' name='hdDoNotSaveColor' id='hdDoNotSaveColor' />")
		        Response.Write("<input type='hidden' name='hdColorRemarks' id='hdColorRemarks' value=''/>")
		        Response.Write("<input type='hidden' id='hdItemColor' name='hdItemColor' />")
		        Response.Write("<input type='hidden' id='hdRateList' name='hdRateList' />")
		        Response.Write("</td>")
		        Response.Write("</tr>")
		        ' --------------------------------------------------------
		        Response.Write("</table>")
            %>
            <!--============================================================================================->
    </form>
    </body>
</html>
