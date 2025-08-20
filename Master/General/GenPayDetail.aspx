<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.GenPayDetail" CodeFile="GenPayDetail.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrGenPayDetail" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()"  style="margin-left:0; margin-right:0; margin-top:0; margin-top:0">
<div runat="server">
<script type="text/javascript" language="javascript">  
	    function EditGenDef(jGenID,jMainID)
			{
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jMainID+"&pRowID=&GenTypeID=05&OptionID=301085000");//,"listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
				return;
			}		
			
			//Fill Combo
    <% 
        JSComboArray(dtFillCbo, "aryCountry") 
    %>	

		    //-------------------------Item matrix---------------------------------------------
		    
		    
    function SaveESalary()
		{
				var f=document.Form1;
				var i;
				var strSalary='';
				var intCount; 
				for(i=0;i<=document.Form1.txtHeadFirst.length-1;i++)
			    { 
			        if(f.CboRoundingFirst[i].value != '' || f.txtHeadFirst[i].value != '')
			        {
			            strSalary = strSalary + ((strSalary=='') ? "" : "~") + 
				            'E' + (i+1) + '|' + f.txtHeadFirst[i].value + '|' + f.TypeFirst[i].value +
				            '|' + f.CboRoundingFirst[i].value + '|' + f.hdHeadFirst[i].value + '|' + (i+1);
					}
		    	}
		    	
		    	for(i=0;i<=document.Form1.txtHeadSecond.length-1;i++)
			    { 
			        if(f.CboRoundingSecond[i].value != '' || f.txtHeadSecond[i].value != '')
			        {
			            strSalary = strSalary + ((strSalary=='') ? "" : "~") + 
				            'D' + (i+1) + '|' + f.txtHeadSecond[i].value + '|' + f.TypeSecond[i].value +
				            '|' + f.CboRoundingSecond[i].value + '|' + f.hdHeadSecond[i].value + '|' + (i+1);
					}
		    	}
		    	
		    	for(i=0;i<=document.Form1.txtHeadThird.length-1;i++)
			    { 
			        if(f.CboRoundingThird[i].value != '' || f.txtHeadThird[i].value != '')
			        {
			            strSalary = strSalary + ((strSalary=='') ? "" : "~") + 
				            'L' + (i+1) + '|' + f.txtHeadThird[i].value + '|' + f.TypeThird[i].value +
				            '|' + f.CboRoundingThird[i].value + '|' + f.hdHeadThird[i].value + '|' + (i+1);
					}
		    	}
		       f.hdSalary.value= strSalary;
		       return true;
		}
   	
  
	function ValidateSalaryHead()
		{
		     if(! SaveESalary())
    	            {
    	                return false;
    	            }
		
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
        
    function OpenForm()
		{
            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/General/GenSalaryHeadDetail.aspx?OptionID=<%=strOptionID%>");
		} 
	function Back()
		{
			if(document.Form1.btnbck.value != 'Home') window.close();
					else parent.location="<%=CommonFxn.GMainPage%>";
		}

	function pload()
		{
		  for(j=0;j< document.Form1.CboRoundingFirst.length;j++)
            {
                FillCombo(document.Form1.CboRoundingFirst[j], aryCountryArray, document.Form1.hdRoundingFirst[j]);
            }
          for(j=0;j< document.Form1.CboRoundingSecond.length;j++)
            {
                FillCombo(document.Form1.CboRoundingSecond[j], aryCountryArray, document.Form1.hdRoundingSecond[j]);
            }
          for(j=0;j< document.Form1.CboRoundingThird.length;j++)
            {
                FillCombo(document.Form1.CboRoundingThird[j], aryCountryArray, document.Form1.hdRoundingThird[j]);
            }
		if(window.opener == null) document.Form1.btnbck.value = 'Home'
				else document.Form1.btnbck.value = 'Exit';

				if(<%=intSaveSuccess%> == 1  && window.opener != null && window.opener.document.Form1 != null)
					{
						if(window.opener.document.Form1.hdLoadStyleID != null)
								window.opener.document.Form1.hdLoadStyleID.value = "<%=strpRowID%>";
						
						if(window.opener.document.Form1.btnPageGo != null && <%=intSaveSuccess%> == 7 )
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
                        Response.Write("   jsSetWindowPosition(900, screen.availHeight-20, true);" & vbNewLine)
                    End If
                %>

		}	
    </script>
</div>
<form id="Form1" method="post" runat="server">
    <div>
  	
			<table cellspacing="0" cellpadding="2" width="100%" border="0">
			<tr class="GroupHead" style="height:22">
				<td noWrap align="left" colspan='5'><a name="Top">&nbsp;Salary Head Details</a>&nbsp;</td>
				<td noWrap align="right">
					<input id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:Back()" type="button" value="Exit" tabindex='76' />&nbsp;
				</td>
			</tr>
    		<tr>    
				    <td noWrap align="left" colspan="3" class="BorderBottom">
					    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
				    </td>
				    <td noWrap align="right" colspan="3" class="BorderRight BorderBottom">&nbsp;
					    <input id="btnsubmit" name="btnsubmit" class="InputButtonBorder XXSmall" type= "submit" value="Update" runat="server" tabindex ='71' />
				    </td>
			</tr>
            <tr>
				    <td class="BorderLeft BorderRight BorderBottom" style="width:1%">&nbsp;Category</td>
				    <td class="BorderBottom" style="width:49%" colspan='2'>
					    <%Response.Write("<input id='txtCategory' name='txtCategory' type='text' style='width:100%' maxlength='200' value='" & GenTable.Rows(0).Item("MainDescr") & "' class='InputNoBorder' tabindex='1'>")%>
				    </td>
				    <td class="BorderLeft BorderRight BorderBottom" style="width:1%">&nbsp;Rounding</td>
				    <td class="BorderBottom" style="width:49%" colspan='2'>
				        <asp:dropdownlist id="cboRounding" runat="server" style="width:100%; height:22" Font-Size="X-Small" TabIndex="3"></asp:dropdownlist>
				    </td>
	           </tr>
	           <tr><td class="FourPX" valign="middle" colspan="6">&nbsp;</td></tr>
			    <tr class="silver" style="height:24">
			   	    <td nowrap align="left" valign='middle' colspan="6" class='BorderTopSilver BorderLeftSilver'>&nbsp;
			   	         <a id="A3" class="questions Bold SmallCaps" href="#Top">Earinings</a>
			   	    </td>
            	</tr>
			    <tr class='GroupHead'>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Sr.No</td>
					    <td align="left" valign="middle" colspan='2' style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Earnings</td>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Rounding</td>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Type</td>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;f{x}</td>
					</tr>
                            <%
                                Dim intLoop  As Integer
                                Dim strRoundingFirst As String
                                Dim strHeadFirst As String
                                Dim strHeadTypeFirst As String
                                Dim strHdFirst As String
                                Dim ar() As String
                                Dim str As String
                                Dim strRF As String
                                Dim i As Integer
                                
                               
                                i = 0
                                str = ""
                                strRF = ""
                                
                                For intLoop = 1 To 11
                                    strHeadFirst = ""
                                    strRoundingFirst = ""
                                    strHeadTypeFirst = ""
                                    strHdFirst = ""
                                    
                                    If strpRowID = "" Then
                                        If intLoop = 1 Then
                                            strHeadFirst = "BASIC"
                                        ElseIf intLoop = 2 Then
                                            strHeadFirst = "DA"
                                        ElseIf intLoop = 3 Then
                                            strHeadFirst = "HRA"
                                        ElseIf intLoop = 4 Then
                                            strHeadFirst = "CONVEYANCE"
                                        ElseIf intLoop = 5 Then
                                            strHeadFirst = "RENEMBURSMENT"
                                        ElseIf intLoop = 11 Then
                                            strHeadFirst = "OT"
                                        End If
                                    End If
                                    
                                    ' Put Row
                                    Response.Write("<tr>")
                                    
                                    If i < dtFirst.Rows.Count Then
                                        str = dtFirst.Rows(i).Item("Fld_Name")
                                        strRF = Left(str, 1)
                                        ar = str.Split(strRF)
                                        If strRF = "E" Then
                                            If intLoop = ar(1) Then
                                                strHdFirst = dtFirst.Rows(i).Item("pRowID")
                                                strHeadFirst = dtFirst.Rows(i).Item("Head_Name")
                                                strRoundingFirst = dtFirst.Rows(i).Item("RndHead")
                                                strHeadTypeFirst = dtFirst.Rows(i).Item("Head_Type")
                                                i = i + 1
                                            Else
                                                
                                            End If
                                        End If
                                    End If
									
                                    ' Sr. No.
									response.write("<td align=right width='1%'>")
									response.write("<Font style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial'>" & intLoop & ".</Font>")
									response.write("</td>")
                                    

                                    ' Earning Head
                                    Response.Write("<td align=left colspan='2' style='width:25%'>")
                                    Response.Write("<input type='text' id='txtHeadFirst' name='txtHeadFirst' style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value='" & strHeadFirst & "'>")
                                    Response.Write("<input type='hidden' id='hdHeadFirst' name='hdHeadFirst' value='" & strHdFirst & "'>")
                                    'Response.Write("<input type='hidden' name='hdpRowIDFirst' value='" & dtHdr.Rows(intLoop).Item("pRowID") & "'>")
                                    Response.Write("</td>")

                                    ' Rounding
                                    Response.Write("<td align=left style='width:25%'>")
                                    Response.Write("<select id='CboRoundingFirst' name='CboRoundingFirst' style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value='' onClick='SetComboValue(this.value, document.Form1.hdRoundingFirst)'></select>")
                                    Response.Write("<input type='hidden' id='hdRoundingFirst' name='hdRoundingFirst' value='" & strRoundingFirst & "'>")
                                    Response.Write("</td>")

                                    ' Type
                                    Response.Write("<td align=left style='width:25%'>")
                                    Response.Write("<select id='TypeFirst' name='TypeFirst' style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<option '" & IIf(Val(strHeadTypeFirst) = 0, " selected ", "") & "' value=0>Variable</option>")
                                    Response.Write("<option '" & IIf(Val(strHeadTypeFirst) = 1, " selected ", "") & "' value=1>Fixed</option>")
                                    Response.Write("</select>")
                                    Response.Write("<input type='hidden' id='hdTypeFirst' name='hdTypeFirst' value=''>")
                                    Response.Write("</td>")

                                    ' Function
                                    Response.Write("<td align=left style='width:24%'>")
                                    Response.Write("<input id='btnFunctionFirst' name='btnFunctionFirst' src='images/imgesSigma.gif' type='button' value='Add' onclick='OpenForm()' />")
                                    Response.Write("<input type='hidden' id='hdFunctionFirst' name='hdFunctionFirst' value=''>")
                                    Response.Write("</td>")
                                    Response.Write("</tr>")
                                Next
						    %>
                <tr><td class="FourPX" valign="middle" colspan="6">&nbsp;</td></tr>
			    <tr class="silver" style="height:24">
			   	    <td nowrap align="left" valign='middle' colspan="6" class='BorderTopSilver BorderLeftSilver'>&nbsp;
			   	         <a id="A1" class="questions Bold SmallCaps" href="#Top">Deductions</a>
			   	    </td>
            	</tr>
                    <tr class='GroupHead'>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Sr.No</td>
					    <td align="left" valign="middle" colspan='2' style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Deduction</td>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Rounding</td>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Type</td>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;f{x}</td>
					</tr>
                            <%
                                Dim strRoundingsecond As String
                                Dim strHeadSecond As String
                                Dim strHeadTypeSecond As String
                                Dim strHdSecond As String
                                i = 0
                                
                                For intLoop = 1 To 10
                                    
                                    strHeadSecond = ""
                                    strRoundingsecond = ""
                                    strHeadTypeSecond = ""
                                    strHdSecond = ""
                                    
                                    If strpRowID = "" Then
                                        If intLoop = 1 Then
                                            strHeadSecond = "PF"
                                        ElseIf intLoop = 2 Then
                                            strHeadSecond = "ESI"
                                        ElseIf intLoop = 3 Then
                                            strHeadSecond = "TDS"
                                        ElseIf intLoop = 4 Then
                                            strHeadSecond = "VPF"
                                        ElseIf intLoop = 5 Then
                                            strHeadSecond = "PROF. TAX"
                                        End If
                                    End If
                                                                        
                                    If i < dtSecond.Rows.Count Then
                                        str = dtSecond.Rows(i).Item("Fld_Name")
                                        strRF = Left(str, 1)
                                        ar = str.Split(strRF)
                                        If strRF = "D" Then
                                            If intLoop = ar(1) Then
                                                strHdSecond = dtSecond.Rows(i).Item("pRowID")
                                                strHeadSecond = dtSecond.Rows(i).Item("Head_Name")
                                                strRoundingsecond = dtSecond.Rows(i).Item("RndHead")
                                                strHeadTypeSecond = dtSecond.Rows(i).Item("Head_Type")
                                                i = i + 1
                                            Else
                                                
                                            End If
                                        End If
                                    End If
                                    
                                    ' Put Row
                                    Response.Write("<tr>")
									
                                    ' Sr. No.
                                    Response.Write("<td align=left width='1%'>")
                                    Response.Write("<Font style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial'>" & intLoop & ".</Font>")
                                    Response.Write("</td>")

                                    'Earning Head
                                    Response.Write("<td align=left colspan='2' style='width:25%'>")
                                    Response.Write("<input type='text' id='txtHeadSecond' name='txtHeadSecond' style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value='" & strHeadSecond & "'>")
                                    Response.Write("<input type='hidden' id='hdHeadSecond' name='hdHeadSecond' value='" & strHdSecond & "'>")
                                    Response.Write("</td>")

                                    'Rounding
                                    Response.Write("<td align=left style='width:25%'>")
                                    Response.Write("<select id='CboRoundingSecond' name='CboRoundingSecond' style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value='' onClick='SetComboValue(this.value, document.Form1.hdRoundingSecond)'></select>")
                                    Response.Write("<input type='hidden' id='hdRoundingSecond' name='hdRoundingSecond' value='" & strRoundingsecond & "'>")
                                    Response.Write("</td>")

                                    'Type
                                    Response.Write("<td align=left style='width:25%'>")
                                    Response.Write("<select id='TypeSecond' name='TypeSecond' style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<option '" & IIf(Val(strHeadTypeSecond) = 0, " selected ", "") & "' value=0>Variable</option>")
                                    Response.Write("<option '" & IIf(Val(strHeadTypeSecond) = 1, " selected ", "") & "' value=1>Fixed</option>")
                                    Response.Write("</select>")
                                    Response.Write("<input type='hidden' id='hdTypeSecond' name='hdTypeSecond' value=''>")
                                    Response.Write("</td>")

                                    'Function
                                    Response.Write("<td align=left style='width:24%'>")
                                    Response.Write("<input id='btnFunctionSecond' name='btnFunctionSecond' src='images/imgesSigma.gif' type='button' value='Add' onclick='OpenForm()' />")
                                    Response.Write("<input type='hidden' id='hdFunctionSecond' name='hdFunctionSecond' value=''>")
                                    Response.Write("</td>")
                                    Response.Write("</tr>")
                                Next
						    %>
                 <tr><td class="FourPX" valign="middle" colspan="6">&nbsp;</td></tr>
			    <tr class="silver" style="height:24">
			   	    <td nowrap align="left" valign='middle' colspan="6" class='BorderTopSilver BorderLeftSilver'>&nbsp;
			   	         <a id="A2" class="questions Bold SmallCaps" href="#Top">Others</a>
			   	    </td>
            	</tr>
                    <tr class='GroupHead'>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Sr.No</td>
					    <td align="left" valign="middle" colspan='2' style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Loans</td>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Rounding</td>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;Type</td>
					    <td align="left" valign="middle" style="BORDER-RIGHT: white 1pt solid; FONT-SIZE: xx-small; COLOR: white; FONT-FAMILY: Verdana, Arial; FONT-VARIANT: small-caps">&nbsp;f{x}</td>
					</tr>
                            <%
                                Dim strRoundingThird As String
                                Dim strHeadThird As String
                                Dim strHeadTypeThird As String
                                Dim strHdThird As String
                                i = 0
                                
                                For intLoop = 1 To 3
                                    
                                    strHeadThird = ""
                                    strRoundingThird = ""
                                    strHeadTypeThird = ""
                                    strHdThird = ""
                                    
                                    If strpRowID = "" Then
                                        If intLoop = 1 Then
                                            strHeadThird = "SLOAN"
                                        End If
                                    End If
                                                                        
                                    If i < dtThird.Rows.Count Then
                                        str = dtThird.Rows(i).Item("Fld_Name")
                                        strRF = Left(str, 1)
                                        ar = str.Split(strRF)
                                        If strRF = "L" Then
                                            If intLoop = ar(1) Then
                                                strHdThird = dtThird.Rows(i).Item("pRowID")
                                                strHeadThird = dtThird.Rows(i).Item("Head_Name")
                                                strRoundingThird = dtThird.Rows(i).Item("RndHead")
                                                strHeadTypeThird = dtThird.Rows(i).Item("Head_Type")
                                                i = i + 1
                                            Else
                                                
                                            End If
                                        End If
                                    End If
                                    
                                    ' Put Row
                                    Response.Write("<tr>")
									
                                    ' Sr. No.
                                    Response.Write("<td align=left width='1%'>")
                                    Response.Write("<Font style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial'>" & intLoop & ".</Font>")
                                    Response.Write("</td>")

                                    ' Earning Head
                                    Response.Write("<td align=left colspan='2' style='width:25%'>")
                                    Response.Write("<input type='text' id='txtHeadThird' name='txtHeadThird' style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value='" & strHeadThird & "'>")
                                    Response.Write("<input type='hidden' id='hdHeadThird' name='hdHeadThird' value='" & strHdThird & "'>")
                                    Response.Write("</td>")

                                    ' Rounding
                                    Response.Write("<td align=left style='width:25%'>")
                                    Response.Write("<select id='CboRoundingThird' id='CboRoundingThird' name='CboRoundingThird' style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value='' onClick='SetComboValue(this.value, document.Form1.hdRoundingFirst)'></select>")
                                    Response.Write("<input type='hidden' id='hdRoundingThird' name='hdRoundingThird' value='" & strRoundingThird & "'>")
                                    Response.Write("</td>")

                                    ' Type
                                    Response.Write("<td align=left style='width:25%'>")
                                    Response.Write("<select id='TypeThird' name='TypeThird' style='FONT-SIZE: x-small; FONT-FAMILY: Verdana, Arial; width: 100%;' maxlength=30 value=''>")
                                    Response.Write("<option '" & IIf(Val(strHeadTypeThird) = 0, "selected ", "") & "' value=0>Variable</option>")
                                    Response.Write("<option '" & IIf(Val(strHeadTypeThird) = 1, " selected ", "") & "' value=1>Fixed</option>")
                                    Response.Write("</select>")
                                    Response.Write("<input type='hidden' id='hdTypeThird' name='hdTypeThird' value=''>")
                                    Response.Write("</td>")

                                    ' Function
                                    Response.Write("<td align=left style='width:24%'>")
                                    Response.Write("<input id='btnFunctionThird' name='btnFunctionThird' src='images/imgesSigma.gif' type='button' value='Add' onclick='OpenForm()' />")
                                    Response.Write("<input type='hidden' id='hdFunctionThird' name='hdFunctionThird' value=''>")
                                    Response.Write("</td>")
                                    Response.Write("</tr>")
                                Next
						    %>
	                </table>
		    <table cellspacing="0" cellpadding="0" width="100%" border="0">
    			    <tr><td colspan="6" class="BorderPageBottom silver XXSmall Italic" style="height:20">&nbsp;<%=strAuditLog%>&nbsp;</td>
					    <td nowrap align="Right" class="BorderPageBottom silver XXSmall" style="height:20">&nbsp;
					         <a id ="Top4" href="#Top">Top</a>
					    </td>
                    </tr>
				    <tr><td>
				        <input type="hidden" id="hdDtlID" name="hdDtlID" />
				        <input type="hidden" id="hdItemID" name="hdItemID" /> 
				        <input type="text" style="WIDTH: 0px; HEIGHT: 0px" name="hdItem" id="hdItem" onfocus="ValidateItem()" />
				        <input type="hidden" id="hdStyleRowID" name="hdStyleRowID" value='<%=strpRowID%>' />
				        <input type="hidden" id="hdDoNotSaveColor" name="hdDoNotSaveColor" />
				        <input type="hidden" name="hdSave" id="hdSave" />
				        <input type="hidden" id="hdSalary" name="hdSalary" value='' />
			        </td></tr>
		    </table>
        </div> 
    </form>
</body>
</html>
