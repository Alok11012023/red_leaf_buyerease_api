<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ComplianceCustomerVendor" CodeFile="ComplianceCustomerVendor.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrComplianceCustomerVendor" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin-bottom:0;margin-left:0px;margin-right:0px;margin-top:0px">
    <div runat="server">
    <script language="javascript">
    	function CallForm(jGenID,jRowID, jType)
			{
				switch (jGenID) {
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VEN' :     // Vendor
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VNC' :     // Vendor Compliance
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceTransNav.aspx?OptionID=301052000&VendorID="+jRowID+"&AssoMainID=02&CustomerID=<%=strCustomerID%>&Mode=0&OpenMode=0");  //,"_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				break;
				    case 'VAW' :     // Vendor's Audit Work-sheet 
				            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceTransEntry.aspx?OptionId=301052000&VendorID=<%=strVendorID%>&AssoMainID=02&CustomerID=<%=strCustomerID%>&pRowID=" + jRowID + "&Mode=" + ( IsBlank(jRowID) ? 1 : 2) +"&Param=");    //,"_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");
            				break;
				    default :
				            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jRowID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
			           }
				return;
    	    }

	    function Close()
		    {
			    window.close(); 
		    }
		function pload()
			{
				<%
                    If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(600, 480, true); " & vbNewLine)
                    End If
				%>
			}
		
		</script>
    </div>
		<form id="Form1" method="post" runat="server">
			    <table cellspacing ='0' cellpadding='2' width='100%' border='0'>
				    <tr class="GroupHead" height='24'>
					    <td colspan='4'>&nbsp;Is Vendor Compliant?</td>
					    <td align="right">&nbsp;
					        <input id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' name='btnClose' />&nbsp;
					    </td>
				    </tr>

				    <tr height='30' class='silver'>
					    <td colspan='2' nowrap width="50%" class="BorderLeftSilver BorderRightSilver BorderBottomWhite" align="center" valign="middle">
                            <%
                                Response.Write("&nbsp;Customer:&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & strCustomerID & Chr(34) & ")'>" & Replace(strCustomerName, "'", "&#39;") & "</a>")
                            %>
					    </td>
					    <td colspan='3' nowrap width="50%" class="BorderRightSilver BorderBottomWhite" align="center" valign="middle">
                            <%
                                Response.Write("&nbsp;Vendor&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "VNC" & Chr(34) & ", " & Chr(34) & strVendorID & Chr(34) & ")'>" & Replace(strVendorName, "'", "&#39;") & "</a>")
                            %>
					    </td>
				    </tr>
				  <%
				      Dim intLoop As Integer
				      Dim strAnchorString As String
				      
				      ' Heading
				      Response.Write("<tr class='silver'>")
				      Response.Write("<td align='center' valign='middle' class='BorderLeftSilver BorderRightWhite BorderBottom questions Bold XXSmall'>Compliance</td>")
				      Response.Write("<td align='center' valign='middle' class='BorderRightSilver BorderBottom questions Bold XXSmall'>Requirement</td>")
				      Response.Write("<td align='center' valign='middle' class='BorderRightWhite BorderBottom questions Bold XXSmall'>Marks<br />Obtained</td>")
				      Response.Write("<td align='center' valign='middle' class='BorderRightWhite BorderBottom questions Bold XXSmall'>Grade<br />Achieved</td>")
				      Response.Write("<td align='center' valign='middle' class='BorderRightSilver BorderBottom questions Bold XXSmall'>Result</td>")
				      Response.Write("</tr>")

				      For intLoop = 0 To dtDtl.Rows.Count - 1
				          strAnchorString = "javascript:CallForm(" & Chr(34) & "VAW" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(intLoop).Item("VendorComplianceRowID")) & Chr(34) & ")'"
				          Response.Write("<tr>")
				          
				          ' Compliance Document
				          Response.Write("<td align='Left' valign='top' class='BorderLeftSilver BorderRight BorderBottom questions'>")
				          Response.Write("" & Trim(dtDtl.Rows(intLoop).Item("ComplianceDescr")) & "&nbsp;</td>")

				          ' Grade Required
				          Response.Write("<td align='center' valign='top' class='BorderRightSilver BorderBottom questions'>")
				          Response.Write("" & Trim(dtDtl.Rows(intLoop).Item("Grade")) & "&nbsp;</td>")

                          If Trim(dtDtl.Rows(intLoop).Item("VendorComplianceRowID")) = "" Then
				              ' Audit Pending
				              Response.Write("<td align='center' colspan='2' valign='top' class='BorderRight BorderBottom'>")
				              Response.Write("<a class='questions' href='" & strAnchorString & "'>Audit Pending</a>&nbsp;</td>")
                          Else
				              ' Marks Obtained
				              Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom'>")
				              Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Format(dtDtl.Rows(intLoop).Item("MarksObtained"), "##0") & "%</a>&nbsp;</td>")

				              ' Grade Obtained
				              Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom'>")
				              Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(intLoop).Item("GradeObtained")) & "</a>&nbsp;</td>")
                          End If
				          ' Result
				          Response.Write("<td align='center' valign='top' class='BorderRightSilver BorderBottom'>")
				          Response.Write("<a class='" & IIf(dtDtl.Rows(intLoop).Item("Pass") = "P", "questions", "ErrorMessage") & "' href='" & strAnchorString & "'>")
				          Response.Write("" & IIf(dtDtl.Rows(intLoop).Item("Pass") = "P", "Pass", "Fail") & "</a>&nbsp;</td>")

				          Response.Write("</tr>")
				      Next
				      Response.Write("<tr><td colspan='5' class='BorderTopSilver NinePX'>&nbsp;</td></tr>")
				  %>
			    <!---------------------------------------------------------->
			  </table>
		</form>
	</body>
</html>
