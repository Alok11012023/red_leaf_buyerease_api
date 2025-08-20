<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GenSalaryHeadDetail" CodeFile="GenSalaryHeadDetail.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrGenSalaryHeadDetail" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
     <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()"  style="margin: 0 0 0 0">
<div runat="server">
<script type="text/javascript" language="javascript">  
	    function EditGenDef(jGenID,jMainID)
			{
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jMainID+"&pRowID=&GenTypeID=05&OptionID=301085000");//,"listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
				return;
			}		
			
			

		    //-------------------------Item matrix---------------------------------------------
   	
  
	function ValidateSalaryHead()
		{
		    var jTotalActivity=0;
			    if(IsBlank(document.Form1.txtCategory.value) )
			        {
				        alert('Please specify Category Name!');
				        document.Form1.txtCategory.focus();
				        return false;
			        }
			return true;
	    }						    
    function CallForm()
        {
            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&rptType=PRODROUTE");
        }    
	function Back()
		{
			if(document.Form1.btnbck.value != 'Home') window.close();
					else parent.location="<%=CommonFxn.GMainPage%>";
		}

	function pload()
		{
				<%
                    If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(650, screen.availHeight-200, true);" & vbNewLine)
                    End If
                %>
					
		}	
    </script>
</div>
<form id="Form1" method="post" runat="server">
    <div>
		<table cellspacing="0" cellpadding="2" width="100%" border="0">
		    <tr class="GroupHead" style="height:22">
			    <td noWrap align="left" colspan='3'><a name="Top">&nbsp;Salary Head Details</a>&nbsp;</td>
			    <td noWrap align="right">
				    <input id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:Back()" type="button" value="Exit" tabindex='76' />&nbsp;
			    </td>
		    </tr>
		    <tr>    
		        <td noWrap align="left" colspan="2" class="BorderBottom">
			        <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
		        </td>
		        <td noWrap align="right" colspan="2" class="BorderRight BorderBottom">&nbsp;
			        <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type= "submit" value="Update" runat="server" tabindex ='71' />
			        <input id="btnSlabs" name="btnSlabs" class="InputButtonBorder XXSmall" type= "submit" value="Slabs" runat="server" tabindex ='71' />
		        </td>
		    </tr>
            <tr>
		        <td class="BorderLeft BorderRight BorderBottom">&nbsp;Slab</td>
		        <td class="BorderBottom" >
		        <%
		            Response.Write("<select id='cboSlab' name='cboSlab' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                    Response.Write("<option value=0>Variable</option>")
                    Response.Write("<option value=1>Fixed</option>")
		            Response.Write("</select>")
		        %>
		        </td>
		        <td class="BorderRight BorderBottom">&nbsp;</td>
		        <td class="BorderRight BorderBottom" align="right">
		        <input type="checkbox" id="Checkbox1" name="chkEditAttd" value='' onclick='' />
					    Edit During Attd.
		        </td>
            </tr>
            <tr>
                <td class="AncHomePage BorderLeft BorderBottom" colspan="4">Formula on
                </td>
                <%--<td class="BorderRight BorderBottom">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>--%>
                   
            </tr>
            <tr>
                <td class="BorderRight BorderBottom" colspan="2" rowspan="6">
                    <%--<textarea id="Formula" style="width:300px; height:160px" name ="Formula" onblur=''></textarea>--%>
                </td>
                <td class="AncHomePage BorderLeft BorderRight BorderBottom" colspan="2">Applicable only if
                </td>
            </tr>
            <tr>
                 <td class="BorderLeft BorderRight BorderBottom">
                 <select id='cboApplicable' name='cboApplicable' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;'></select>
                    
                </td>
                <td class="BorderRight BorderBottom">
                    <input type='text' class='' id="txtApplicable" name="txtApplicable" value='' maxlength='60' />
                </td>
            </tr>
            <tr>
                <td class="AncHomePage BorderLeft BorderRight BorderBottom" colspan="2">Ceiling On the Earning for
                </td>
            </tr>
            <tr>
                <td class="BorderLeft BorderRight BorderBottom">Basic
                </td>
                <td class="BorderRight BorderBottom">
                    <input type='text' class='' id="txtBasic" name="txtBasic" value='' maxlength='60' />
                </td>
            </tr>
            <tr>
                <td class="AncHomePage BorderLeft BorderRight BorderBottom" colspan="2">Remarks
                </td>
            </tr>
            <tr>
                <td class="BorderLeft BorderRight" colspan="2">
                    <textarea id="Remarks" style="width:250px; height:30px" name ="Remarks" onblur=''></textarea>
                </td>
            </tr>
            <tr>
                <td class="BorderTop">&nbsp;</td>
                <td class="BorderTop">%age</td>
                <td class="BorderTop">Ceiling</td>
                <td class="BorderTop">&nbsp;</td>
            </tr>
            <tr>
                <td class="BorderTop BorderRight BorderBottom">&nbsp;Employees</td>
                <td class="BorderTop BorderRight BorderBottom">
                    <input type='text' class='' id="txtEmpAge" name="txtEmpAge" value='' maxlength='60' />
                </td>
                <td class="BorderTop BorderRight BorderBottom" colspan="2">
                    <input type='text' class='' id="txtEmpCeiling" name="txtEmpCeiling" value='' maxlength='60' />
                </td>
            </tr>
            <tr>
                <td class="BorderRight BorderBottom">&nbsp;Employer's&nbsp;</td>
                <td class="BorderRight BorderBottom">
                    <input type='text' class='' id="txtEmplAge1" name="txtEmplAge1" value='' maxlength='60' />
                </td>
                <td class="BorderRight BorderBottom" colspan="2">
                    <input type='text' class='' id="txtEmplCeiling1" name="txtEmplCeiling1" value='' maxlength='60' />
                </td>
            </tr>
            <tr>
                <td align="right" class="BorderRight BorderBottom">&nbsp;</td>
                <td class="BorderRight BorderBottom">
                    <input type='text' class='' id="txtEmplAge2" name="txtEmplAge2" value='' maxlength='60' />
                </td>
                <td class="BorderRight BorderBottom" colspan="2">
                    <input type='text' class='' id="txtEmplCeiling2" name="txtEmplCeiling2" value='' maxlength='60' />
                </td>
            </tr>
	           <%--<tr><td class="FourPX" valign="middle" colspan="6">&nbsp;</td></tr>
			    <tr class="silver" style="height:24">
			   	    <td nowrap align="left" valign='middle' colspan="6" class='BorderTopSilver BorderLeftSilver'>&nbsp;
			   	         <a id="Earnings" class="questions Bold SmallCaps" href="#Top">Earnings</a>
			   	    </td>
            	</tr>
					<tr><td colspan="6" style="BORDER-RIGHT: thin solid; BORDER-TOP: thin solid; BORDER-LEFT: thin solid; BORDER-BOTTOM: thin solid">
						<table width="100%" cellpadding="1" cellspacing="0" style="border-color:#466542; border:1">
							<tr class='GroupHead'>
							<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Sr.No</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Earnings Head</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Rounding</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Type</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;f{x}</td>
							</tr>
                            <%
                                Dim intLoop, intItemCount As Integer
                                Dim strCompName As String
                                Dim blnCompDisable As Boolean
                                Dim blnGroupSel, blnColorSel, blnSizeSel As Boolean
                                Dim strRoundingFirst As String
                                
                                For intLoop = 1 To 11
                                    'If GenDetail1.Rows.count > 0 then
                                    '	strCompName = GenDetail1.Rows(0).Item("Level" & intLoop)
                                    '	blnGroupSel = Iif(GenDetail1.Rows(0).Item("Group" & intLoop)>0, True, False)
                                    'Else
                                    '	strCompName = ""
                                    '	blnGroupSel = False
                                    '	blnColorSel = False
                                    '	blnSizeSel = False
                                    'End If
                                    'blnCompDisable = iif(intmode=0 Or (intItemCount > 0 and Trim(strCompName) = ""), True, False )

                                    ' Put Row
                                    Response.Write("<tr>")
									
                                    ' Sr. No.
                                    Response.Write("<td align=right width='1%'>")
                                    Response.Write("<Font style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial'>" & intLoop & ".</Font>")
                                    Response.Write("</td>")

                                    ' Earning Head
                                    Response.Write("<td align=left>")
                                    Response.Write("<input type='text' name='txtLevel' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<input type='hidden' name='txtLevel2' value=''>")
                                    Response.Write("</td>")

                                    ' Rounding
                                    strRoundingFirst = ""
                                    'If Trim(dtFillCbo.Rows(intLoop).Item("MainID")) <> "" Then strRoundingFirst = Trim(dtFillCbo.Rows(intLoop).Item("MainID"))
                                    Response.Write("<td align=left>")
                                    'Response.Write("<input type='text' name='txtLevel1' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<select id='CboRoundingFirst' name='CboRoundingFirst' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value='' onClick='SetComboValue(this.value, document.Form1.hdRoundingFirst)'></select>")
                                    Response.Write("<input type='hidden' name='hdRoundingFirst' value='" & strRoundingFirst & "'>")
                                    Response.Write("</td>")

                                    ' Type
                                    Response.Write("<td align=left>")
                                    'Response.Write("<input type='text' name='txtLevel3' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<select id='TypeFirst' name='TypeFirst' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<option value=0>Variable</option>")
	                                Response.Write("<option value=1>Fixed</option>")
	                                response.Write("</select>")
                                    Response.Write("<input type='hidden' name='txtLevel4' value=''>")
                                    Response.Write("</td>")

                                    ' Function
                                    Response.Write("<td align=left>")
                                    'Response.Write("<input type='text' name='txtLevel4' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<input id='btnFunctionFirst' name='btnFunctionFirst' src='images/imgesSigma.gif' type='button' value='Add' onclick='' />")
                                    Response.Write("<input type='hidden' name='txtLevel5' value=''>")
                                    Response.Write("</td>")
                                Next
								%>
                        </table>
                    </td>
                    </tr>
                <tr><td class="FourPX" valign="middle" colspan="6">&nbsp;</td></tr>
			    <tr class="silver" style="height:24">
			   	    <td nowrap align="left" valign='middle' colspan="6" class='BorderTopSilver BorderLeftSilver'>&nbsp;
			   	         <a id="A1" class="questions Bold SmallCaps" href="#Top">Deductions</a>
			   	    </td>
            	</tr>
					<tr><td colspan="6" style="BORDER-RIGHT: thin solid; BORDER-TOP: thin solid; BORDER-LEFT: thin solid; BORDER-BOTTOM: thin solid">
						<table width="100%" cellpadding="1" cellspacing="0" style="border-color:#466542; border:1">
							<tr class='GroupHead'>
							<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Sr.No</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Deduction Head</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Rounding</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Type</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;f{x}</td>
							</tr>
                            <%
                                dim strRoundingSecond as String
                                
                                For intLoop = 1 To 11
                                    'If GenDetail1.Rows.count > 0 then
                                    '	strCompName = GenDetail1.Rows(0).Item("Level" & intLoop)
                                    '	blnGroupSel = Iif(GenDetail1.Rows(0).Item("Group" & intLoop)>0, True, False)
                                    'Else
                                    '	strCompName = ""
                                    '	blnGroupSel = False
                                    '	blnColorSel = False
                                    '	blnSizeSel = False
                                    'End If
                                    'blnCompDisable = iif(intmode=0 Or (intItemCount > 0 and Trim(strCompName) = ""), True, False )

                                    ' Put Row
                                    Response.Write("<tr>")
									
                                    ' Sr. No.
                                    Response.Write("<td align=right width='1%'>")
                                    Response.Write("<Font style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial'>" & intLoop & ".</Font>")
                                    Response.Write("</td>")

                                    ' Earning Head
                                    Response.Write("<td align=left>")
                                    Response.Write("<input type='text' name='txtLevel' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<input type='hidden' name='txtLevel2' value=''>")
                                    Response.Write("</td>")

                                    ' Rounding
                                    strRoundingSecond = ""
                                    Response.Write("<td align=left>")
                                    'Response.Write("<input type='text' name='txtLevel1' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<select id='CboRoundingSecond' name='CboRoundingSecond' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value='' onClick='SetComboValue(this.value, document.Form1.hdRoundingSecond)'></select>")
                                    Response.Write("<input type='hidden' name='hdRoundingSecond' value=''>")
                                    Response.Write("</td>")

                                    ' Type
                                    Response.Write("<td align=left>")
                                    'Response.Write("<input type='text' name='txtLevel3' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<select id='TypeSecond' name='TypeSecond' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<option value=0>Variable</option>")
	                                Response.Write("<option value=1>Fixed</option>")
	                                response.Write("</select>")
                                    Response.Write("<input type='hidden' name='txtLevel4' value=''>")
                                    Response.Write("</td>")

                                    ' Function
                                    Response.Write("<td align=left>")
                                    'Response.Write("<input type='text' name='txtLevel4' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<input id='btnFunctionSecond' name='btnFunctionSecond' type='button' value='Add' onclick='' />")
                                    Response.Write("<input type='hidden' name='txtLevel5' value=''>")
                                    Response.Write("</td>")
                                Next
								%>
                        </table>
                    </td>
                    </tr>
                    <tr><td class="FourPX" valign="middle" colspan="6">&nbsp;</td></tr>
			    <tr class="silver" style="height:24">
			   	    <td nowrap align="left" valign='middle' colspan="6" class='BorderTopSilver BorderLeftSilver'>&nbsp;
			   	         <a id="A2" class="questions Bold SmallCaps" href="#Top">Others</a>
			   	    </td>
            	</tr>
					<tr><td colspan="6" style="BORDER-RIGHT: thin solid; BORDER-TOP: thin solid; BORDER-LEFT: thin solid; BORDER-BOTTOM: thin solid">
						<table width="100%" cellpadding="1" cellspacing="0" style="border-color:#466542; border:1">
							<tr class='GroupHead'>
							<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Sr.No</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Loan Head</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Rounding</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Type</td>
								<td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; font-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;f{x}</td>
							</tr>
                            <%
                                dim strRoundingThird as String
                                For intLoop = 1 To 3
                                    'If GenDetail1.Rows.count > 0 then
                                    '	strCompName = GenDetail1.Rows(0).Item("Level" & intLoop)
                                    '	blnGroupSel = Iif(GenDetail1.Rows(0).Item("Group" & intLoop)>0, True, False)
                                    'Else
                                    '	strCompName = ""
                                    '	blnGroupSel = False
                                    '	blnColorSel = False
                                    '	blnSizeSel = False
                                    'End If
                                    'blnCompDisable = iif(intmode=0 Or (intItemCount > 0 and Trim(strCompName) = ""), True, False )

                                    ' Put Row
                                    Response.Write("<tr>")
									
                                    ' Sr. No.
                                    Response.Write("<td align=right width='1%'>")
                                    Response.Write("<Font style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial'>" & intLoop & ".</Font>")
                                    Response.Write("</td>")

                                    ' Earning Head
                                    Response.Write("<td align=left>")
                                    Response.Write("<input type='text' name='txtLevel' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<input type='hidden' name='txtLevel2' value=''>")
                                    Response.Write("</td>")

                                    ' Rounding
                                    strRoundingThird = ""
                                    Response.Write("<td align=left>")
                                    'Response.Write("<input type='text' name='txtLevel1' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<select id='CboRoundingThird' name='CboRoundingThird' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value='' onClick='SetComboValue(this.value, document.Form1.hdRoundingThird)'></select>")
                                    Response.Write("<input type='hidden' name='hdRoundingThird' value=''>")
                                    Response.Write("</td>")

                                    ' Type
                                    Response.Write("<td align=left>")
                                    'Response.Write("<input type='text' name='txtLevel3' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<select id='TypeThird' name='TypeThird' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<option value=0>Variable</option>")
	                                Response.Write("<option value=1>Fixed</option>")
	                                response.Write("</select>")
                                    Response.Write("<input type='hidden' name='txtLevel4' value=''>")
                                    Response.Write("</td>")

                                    ' Function
                                    Response.Write("<td align=left>")
                                    'Response.Write("<input type='text' name='txtLevel4' style='FONT-SIZE: x-small; COLOR: #466542; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<input id='btnFunctionThird' name='btnFunctionThird' type='button' value='Add' onclick='' />")
                                    Response.Write("<input type='hidden' name='txtLevel5' value=''>")
                                    Response.Write("</td>")
                                Next
								%>
                        </table>
                    </td>
                    </tr>
	           </table>
		    <table cellspacing="0" cellpadding="0" width="100%" border="0">
    			    <tr><td colspan="6" class="BorderPageBottom silver XXSmall Italic" style="height:20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					    <td nowrap align="Right" class="BorderPageBottom silver XXSmall" style="height:20">&nbsp;
					         <a id ="Top4" href="#Top">Top</a>
					    </td>
                    </tr>
				    <tr><td>
				        <input type="hidden" id="hdDtlID" name="hdDtlID" />
				        <input type="hidden" name="hdItemID" /> 
				        <input type="text" style="WIDTH: 0px; HEIGHT: 0px" name="hdItem" onfocus="ValidateItem()" />
				        <input type="hidden" id="hdStyleRowID" name="hdStyleRowID" value='<%=strpRowID%>' />
				        <input type="hidden" name="hdDoNotSaveColor" />
				        <input type="hidden" name="hdSave" id="hdSave" />
			        </td></tr>--%>
		    </table>
        </div> 
    </form>
</body>
</html>
