<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.QualityDefType" CodeFile="QualityDefType.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrQualityDefType" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
        <style type="text/css">.MultiListDefect { BEHAVIOR: url(QualityDefects.htc) }	</style>	
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">  

    // ------- Load Details -----------------------------------------------------------------------
         <%
            Dim intLoop, intLoop1 as integer
            Dim strValue, strValue2, strDefectTypeID, strDefectTypeDescr as string
            
            For intLoop = 1 to intQualityDefectCount
                strDefectTypeID = Format(intLoop, "00")
                strDefectTypeDescr = IIf(intLoop = 1, "Critical Defect(s)", IIf(intLoop = 2, "Major Defect(s)", IIf(intLoop = 3, "Minor Defect(s)", IIf(intLoop = 4, "Measuerment", "Observation " & (intLoop-4)))))
                
                Response.write("function LoadDetails" & strDefectTypeID & "() {" & vbnewline)
                strValue = "Sr.<br />No.|" & Iif(intMode > 0, "<a class=""AncHomePage XXSmall"" href=javascript:AddDetails" & strDefectTypeID & "(2)>Add " & strDefectTypeDescr & "</a>",strDefectTypeDescr) _
                    & "|Remove"
                Response.write("tblDefect" & strDefectTypeID & ".heading = '" & strValue & "';" & vbnewline)

                drDefect = dtDtl.Select("DefectType = '" & strDefectTypeID & "'")
                For intLoop1 = 0 to drDefect.length-1
                    strValue2 = Iif(Trim(drDefect(intLoop1).item("pRowID"))="","New " & strDefectTypeID & intLoop1,Trim(drDefect(intLoop1).item("pRowID")))
                    strValue = strValue2 & "|" & Replace(Trim(drDefect(intLoop1).item("DefectDescr")), "'", "&#39;") _
                        & "|" & Val(drDefect(intLoop1).item("RemoveFlag"))
                    Response.Write("tblDefect" & strDefectTypeID & ".addItem('" & strValue & "', '" & strValue2 &"'," & intMode & ", '" & strDefectTypeID & "' );" & vbnewline)
                Next
                Response.write("}" & vbnewline & vbnewline)

                Response.write("function AddDetails" & strDefectTypeID & "(jCallFrom) {" & vbnewline)
                    Response.Write("tblDefect" & strDefectTypeID & ".addItem('||', 'New " & strDefectTypeID & "' + (tblDefect" & strDefectTypeID & ".records)," & intMode & ", '" & strDefectTypeID & "' );" & vbnewline)
                    Response.Write("if(document.Form1.txtDescr" & strDefectTypeID & ".length == null)" & vbnewline)
                    Response.Write("document.Form1.txtDescr" & strDefectTypeID & ".focus();" & vbnewline)
                    Response.Write("else" & vbnewline)
                    Response.Write("document.Form1.txtDescr" & strDefectTypeID & "[document.Form1.txtDescr" & strDefectTypeID & ".length-1].focus();" & vbnewline)
                Response.write("}" & vbnewline & vbnewline)
            Next
            Response.write("// --------------------------------------------------------------------------------------------" & vbnewline & vbnewline)

            Response.write("// ------ Save Details ------------------------------------------------------------------------" & vbnewline & vbnewline)
            Response.write("function SaveDetails() {" & vbnewline)
            Response.write("var i, str='';" & vbnewline)
            For intLoop = 1 to intQualityDefectCount
                strDefectTypeID = Format(intLoop, "00")
                Response.Write("if(document.Form1.txtDescr" & strDefectTypeID & " != null) {" & vbnewline)
                Response.Write("if(document.Form1.txtDescr" & strDefectTypeID & ".length == null)" & vbnewline)
                        Response.write("{" & vbnewline)
                            Response.write("str += ( IsBlank(str) ? '' : '~') + '" & strDefectTypeID & "' " & vbnewline)
                            Response.write(" +'|'+ document.Form1.hdpRowID" & strDefectTypeID & ".value " & vbnewline)
                            Response.write(" +'|'+ document.Form1.txtDescr" & strDefectTypeID & ".value " & vbnewline)
                            Response.write(" +'|'+ ((document.Form1.ChkUserRem" & strDefectTypeID & ".checked) ? 1 : 0 );" & vbnewline)
                        Response.write("}" & vbnewline)
                    Response.write("else" & vbnewline)
                    Response.write("{" & vbnewline)
                        Response.write("for(i=0;i<document.Form1.txtDescr" & strDefectTypeID & ".length;i++)" & vbnewline)
                            Response.write("{" & vbnewline)
                                Response.write("str += ( IsBlank(str) ? '' : '~') + '" & strDefectTypeID & "' " & vbnewline)
                                Response.write(" +'|'+ document.Form1.hdpRowID" & strDefectTypeID & "[i].value " & vbnewline)
                                Response.write(" +'|'+ document.Form1.txtDescr" & strDefectTypeID & "[i].value " & vbnewline)
                                Response.write(" +'|'+ ((document.Form1.ChkUserRem" & strDefectTypeID & "[i].checked) ? 1 : 0 );" & vbnewline)
                            Response.write("}" & vbnewline)
                    Response.write("}" & vbnewline)
                Response.write("}" & vbnewline & vbnewline)
            Next
                Response.write("document.Form1.hdSaveDetail.value = str;" & vbnewline)
                Response.write("return true;" & vbnewline)
            Response.write("}" & vbnewline & vbnewline)
        %>
    function Save()
	    {	
	    	if(!SaveDetails()) return false;
            return true;
        }
    // --------------------------------------------------------------------------------------------
    
    function CallForm(jGenID,jType)
		{
			switch (jGenID) {
			    case 'CUS' :     // Customer
        				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
        				break;
        		case 'QDEFECTS':            //Printing Report
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&rptType="+jGenID+"");
            				break;				
			    default :
			            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
		           }
			return;

	    }		

	function Back()
		{
			if(document.Form1.btnbck.value != 'Home') window.close();
					else parent.location="<%=CommonFxn.GMainPage%>";
		}

	function pload()
		{
                InitJS('QUALITYDEFECT', QualityDefType, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
			    if(window.opener == null) document.Form1.btnbck.value = 'Home'
				    else document.Form1.btnbck.value = 'Exit';

				if(<%=intSaveSuccess%> == 1  && window.opener != null && window.opener.document.Form1 != null)
					{
						if(window.opener.document.Form1.hdQDRowID != null)
								window.opener.document.Form1.hdQDRowID.value = "<%=strpRowID%>";
						
						if(window.opener.document.Form1.btnPageGo != null)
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
				
				if(<%=intSaveSuccess%> == 7) window.close();

                if(<%=intMode%> == 1 && document.Form1.cboProduct != null)
    				    document.Form1.cboProduct.focus();
	    			else document.Form1.btnbck.focus();


                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(780, 580, true);" & vbNewLine)
	                End If
                %>
		}	
    </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellspacing="0" cellpadding="2" width="100%" border="0">
			    <tr class="GroupHead" height="22">
				    <td width='90%' noWrap align="left" colspan='4'><a name="Top">&nbsp;Quality Defects</a>&nbsp;</td>
				    <td width='10%' noWrap align="right">
					    <input id="btnbck" name="btnbck" class='InputTopButton' onclick="javascript:Back()" type="button" value="Exit" TabIndex='76' />&nbsp;
				    </td>
			    </tr>
			
                <%If lblErrorMsg.Visible Then %>
                    <tr>    
                        <td noWrap align="left" colspan="5" class="BorderBottom">
                            <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>&nbsp;
                        </td>
                    </tr>
                <%End If %>

                <tr>
			        <td width='1%' class="BorderLeft BorderRight">
				        <%="&nbsp;" & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "035" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Product</a>"%>
   				     </td>
			        <td width='39%' class="BorderRight">
			            <asp:dropdownlist id="cboProduct" runat="server" Height="19px" Width="200px" Font-Size="x-small"></asp:dropdownlist>
			        </td>
			        <td width='1%' class="BorderRight">
				        <%="&nbsp;" & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ")'>Customer</a>"%>
   				    </td>
			        <td width='39%' class="BorderRight">
			            <asp:dropdownlist id="cboCustomer" runat="server" Height="19px" Width="200px" Font-Size="x-small"></asp:dropdownlist>
			       </td>
			        <td width='20%' noWrap align="right" class="BorderRight">
                        <input id="btnUpdate" name="btnUpdate" class="InputButtonBorder XXSmall" type="submit" value="Update" runat="server" tabindex ='91' style="Width: 60px; HEIGHT: 20px" />
                        <input id="btnCopy" name="btnCopy" class="InputButtonBorder XXSmall" type="submit" value="Save As" runat="server" tabindex ='92' style="Width: 60px; HEIGHT: 20px" />
                        <%If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then%>
					        <input type="button" id="btnPrint" name="btnPrint" value="Print" onclick="CallForm('QDEFECTS')" class="InputButtonBorder XXSmall" style="Width: 60px; HEIGHT: 20px" />
					    <%End if%>    
			        </td>
                </tr>
            </table>

            <%
                DisplayDefects


                Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr height='22px'>")
                Response.Write("<td colspan='5' align='left' valign='middle' class='BorderPageBottom silver XXSmall Italic'>")
                Response.Write("&nbsp;" & Trim(strAuditLog) & "&nbsp;</td>")
                Response.Write("<td nowrap align='right' valign='middle' class='BorderPageBottom silver XXSmall Italic'>")
                Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                    & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                    & " href='javascript:RestoreFormContent()' class='questions XXSmall'>Restore Hidden Components</a></span>")
                Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
            %>
	            

			<input type="hidden" name="hdQDRowID" id="hdQDRowID" value="<%=strpRowID%>" /> 
			<input type="hidden" name="hdSaveDetail" id="hdSaveDetail" /> 
    </form>
</body>
</html>
