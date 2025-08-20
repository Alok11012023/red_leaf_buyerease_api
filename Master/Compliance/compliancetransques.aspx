<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ComplianceTransQues" CodeFile="ComplianceTransQues.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrComSeq" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link runat="server" id="cssLink" rel="stylesheet" type="text/css">
</head>
	<body onload="pload()" style = "margin : 0 0 0 0">
    <div runat="server">
    <script language="javascript">
		
    // ===== Compute Grades =======================================================================
	function CalcTotalInfo(obj, objTotal)
	    {
	        if(obj == null) return;

	        var i, jTotInfo1 = 0;
	        
            if(obj.length == null) 
                    {
                        obj.value = getInteger(obj.value);
                        jTotInfo1 += getInteger(obj.value);
                    }
                else
                    {    
                        for(i=0;i<obj.length;i++)
                            {   
                                obj.value = getInteger(obj[i].value);
                                jTotInfo1 += getInteger(obj[i].value);
    	                    }  
                   }
             objTotal.value = jTotInfo1;
		}	

	function CalcCboChange(jIdx)
	    {
	        if(document.Form1.cboApp == null) return;
	        var jApp;

            if(document.Form1.txtObtainedMarks.length == null) 
                    {
	                    jApp = getInteger(document.Form1.cboApp.value);
                        document.Form1.txtObtainedMarks.disabled = (jApp==2);
                        document.Form1.txtObtainedMarks.value = ( (jApp == 2) ? '' : ( (jApp == 1) ? 0 : getInteger(document.Form1.txtMaxMarks.value) ) );
                        if(jApp != 2) document.Form1.txtObtainedMarks.focus();
                    }
               else {
	                    jApp = getInteger(document.Form1.cboApp[jIdx].value);
                        document.Form1.txtObtainedMarks[jIdx].disabled = (jApp==2);
                        document.Form1.txtObtainedMarks[jIdx].value = ( (jApp == 2) ? '' : ( (jApp == 1) ? 0 : getInteger(document.Form1.txtMaxMarks[jIdx].value) ) );
                        if(jApp != 2) document.Form1.txtObtainedMarks[jIdx].focus();
                    }      
            CalcMarksObtained();  
		}	

	function CalcMarksObtained()
	    {
	        if(document.Form1.txtObtainedMarks == null) return;

	        var i, jApp, jTotalMaxMarks = 0, jTotalObtained = 0, jCriticalFailed=0;
	        
            if(document.Form1.txtObtainedMarks.length == null) 
                    {
                        if(jCriticalFailed==0 && getInteger(document.Form1.hdCritical.value)>0 && getInteger(document.Form1.cboApp.value) == 1)
                            jCriticalFailed = 1;

                        document.Form1.txtObtainedMarks.value = getInteger(document.Form1.txtObtainedMarks.value);
                        if(getInteger(document.Form1.txtObtainedMarks.value) > getInteger(document.Form1.txtMaxMarks.value) )
                            document.Form1.txtObtainedMarks.value = getInteger(document.Form1.txtMaxMarks.value);

                        if (getInteger(document.Form1.cboApp.value) == 2) document.Form1.txtObtainedMarks.value = '';
                           else {
                                    jTotalObtained += getInteger(document.Form1.txtObtainedMarks.value);
                                    jTotalMaxMarks += getInteger(document.Form1.txtMaxMarks.value);
                                }
                    }
                else
                    {    
                        for(i=0;i<document.Form1.txtObtainedMarks.length;i++)
                            {   
                                if(jCriticalFailed==0 && getInteger(document.Form1.hdCritical[i].value)>0 && getInteger(document.Form1.cboApp[i].value) == 1)
                                    jCriticalFailed = 1;
                                
                                document.Form1.txtObtainedMarks[i].value = getInteger(document.Form1.txtObtainedMarks[i].value);
                                if(getInteger(document.Form1.txtObtainedMarks[i].value) > getInteger(document.Form1.txtMaxMarks[i].value) )
                                    document.Form1.txtObtainedMarks[i].value = getInteger(document.Form1.txtMaxMarks[i].value);
                                    
                                if (getInteger(document.Form1.cboApp[i].value) == 2) document.Form1.txtObtainedMarks[i].value = '';
                                    else {
                                            jTotalObtained += getInteger(document.Form1.txtObtainedMarks[i].value);
                                            jTotalMaxMarks += getInteger(document.Form1.txtMaxMarks[i].value);
                                        }
    	                    }  
                   }
             document.Form1.txtTotalObtMarks.value = ( (jCriticalFailed==1) ? 0 : jTotalObtained);
             document.Form1.txtTotalMaxMarks.value = jTotalMaxMarks;
		}	
    // ===== End - Compute Grades =================================================================
    
    // ===== Save =================================================================================
	function CallSubmit()					
		{		
		     var k, str = '', jFldSep = '!~|';
		     if(document.Form1.txtComments == null) return;
		     
		     if(document.Form1.txtComments.length == null)
		            {
                        str += ((str=='') ? "" : "|~!") + document.Form1.hdpRowID.value 
                            + jFldSep + document.Form1.hdQuesRowID.value
                            + jFldSep + document.Form1.txtComments.value
                            + jFldSep + document.Form1.txtRemarks.value;
                        
                        str += jFldSep;
                        if(document.Form1.cboApp != null) 
					        str += document.Form1.cboApp.value;
						        
                        str += jFldSep;
                        if(document.Form1.txtObtainedMarks != null) 
					        str += document.Form1.txtObtainedMarks.value;
						        
                        str += jFldSep;
                        if(document.Form1.txtInfo1 != null) 
					        str += document.Form1.txtInfo1.value;

                        str += jFldSep;
                        if(document.Form1.txtInfo2 != null) 
					        str += document.Form1.txtInfo2.value;
		            }
		        else
		            {
		                for(k=0;k<document.Form1.txtComments.length;k++)
		                   {  
		                        str += ((str=='') ? "" : "|~!") + document.Form1.hdpRowID[k].value 
		                            + jFldSep + document.Form1.hdQuesRowID[k].value
		                            + jFldSep + document.Form1.txtComments[k].value
		                            + jFldSep + document.Form1.txtRemarks[k].value;
		                        
		                        str += jFldSep;
		                        if(document.Form1.cboApp != null && document.Form1.cboApp[k] != null) 
							        str += document.Form1.cboApp[k].value;
								        
		                        str += jFldSep;
		                        if(document.Form1.txtObtainedMarks != null && document.Form1.txtObtainedMarks[k] != null) 
							        str += document.Form1.txtObtainedMarks[k].value;
								        
		                        str += jFldSep;
		                        if(document.Form1.txtInfo1 != null && document.Form1.txtInfo1[k] != null) 
							        str += document.Form1.txtInfo1[k].value;

		                        str += jFldSep;
		                        if(document.Form1.txtInfo2 != null && document.Form1.txtInfo2[k] != null) 
							        str += document.Form1.txtInfo2[k].value;
		                   }
		            }
		     
             document.Form1.hdFormValues.value = str;	    
			 return true;
		}	
    // ===== End - Save ===========================================================================
    // ===== Form Level Function ==================================================================
	function OpenDetails(jType, jID)
	    {
	        if(jType == 'COM')  //Compliance
	            {
	               window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Compliance/ComplianceSetup.aspx?OptionId=301084000&pRowID="+jID+"&Mode=1&Param=1|");   //,"_blank","toolbar=no, status=yes, scrollbars"); 
	            } 
	        else if(jType == 'VEN')  //Vendor profile
	            {
	                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jID+"&Mode=1&Param=1|");   //,"_blank","toolbar=no, status=yes, scrollbars");
	            }
	        else if(jType == 'CUS')  //Customer
	            {
	                if(IsBlank(jID)) window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=&Mode=1&Param=1|");   //,"_blank","toolbar=no, status=yes, scrollbars");
	                    else window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jID+"&Mode=1&Param=1|");   //,"_blank","toolbar=no, status=yes, scrollbars");
	            }
	        else if(jType == 'USM')  //UserMst Nav
	            {
	                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserMaster.aspx?OptionID=301083000");   //,"_blank","toolbar=no, status=yes, scrollbars");
	            }
	        else if(jType == 'UPR')  //User Profile
	            {
	                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/UserMaster/UserEntry.aspx?OptionID=301083000&UserID="+jID);   //,"_blank","toolbars=no, scrollbars, status");
	            }            
	    }
	    </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table width="100%" cellspacing="0" cellpadding="1" border="0">
				<tr class="GroupHead" height="22">
				    <td noWrap align="left" colspan="3" height="22">
				        &nbsp;Audit Work-sheet&nbsp;&nbsp;(Audit No. - <%=Iif(Trim(strHdrID)="","NEW",FrontObject.removeZeros(strHdrID, 3))%>)
				    </td>
					<td valign="middle" noWrap align="right">&nbsp;
							<%if intOpenMode <> 1 then%>
								<input id="btnbck" class="InputTopButton" style="WIDTH: 46px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnbck" />
							<%End if%>
						&nbsp;
					</td>
			    </tr>
				<tr height="28">
				    <td align="left" colspan="2" valign="middle" class="BorderLeft BorderBottom">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				    <td nowrap colspan="2" align="right" valign="middle" class="BorderBottom BorderRight">&nbsp;
			            <input id='btnUpdate' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' runat="server" type="submit" value='Update' name='btnUpdate' TabIndex='97' />
		                &nbsp;
					</td>
				</tr>

    			<!--Header------------------------------------------------->
			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="1%">&nbsp;Compliance&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight" width="79%">
					    <%Response.Write("<a class='AncHomePage' href='javascript:OpenDetails(" & Chr(34) & "COM" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ComplianceID") & Chr(34) & ")'>" & Trim(dtHdr.Rows(0).Item("ComplianceDescr")) & "</a>")%>
					    &nbsp;
					</td>
					<td nowrap class="BorderRight BorderBottom" width="1%">&nbsp;Audit Date&nbsp;</td>
					<td noWrap class="BorderRight BorderBottom" width="19%">                          
					   <% 
					       Response.Write("<input id='txtDate' name='txtDate' type='text' maxLength='10' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AuditDate"), intDtFormat) & "' readonly class='InputNoBorder' style='width:100px' >")
					   %>
					</td>
			    </tr>
			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="1%">&nbsp;Vendor&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight" width="79%">
						<%Response.Write("<a class='AncHomePage' href='javascript:OpenDetails(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'>" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>")%>
					&nbsp;</td>
					
					<td nowrap class="BorderRight BorderBottom" width="1%">&nbsp;Auditor&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight" width="19%">                    
						<%Response.Write("<a class='AncHomePage' href='javascript:OpenDetails(" & Chr(34) & "UPR" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("AuditorID")) & Chr(34) & ")'>" & Trim(dtHdr.Rows(0).Item("AuditorName")) & "</a>")%>
					&nbsp;</td>
			    </tr>
			    <%If Trim(dtHdr.Rows(0).Item("LocName")) & Trim(dtHdr.Rows(0).Item("CustomerName")) <> "" Then%>
			    <tr>    
					<td nowrap class="BorderLeft BorderRight BorderBottom" width="1%">&nbsp;<%=IIf(Trim(dtHdr.Rows(0).Item("LocName")) = "", "", "Location")%>&nbsp;</td>
					<td nowrap class=" BorderBottom BorderRight" width="79%">
					    <%Response.Write(Trim(dtHdr.Rows(0).Item("LocName")))%>
					&nbsp;</td>

					<td nowrap class="BorderRight BorderBottom" width="1%">&nbsp;<%=IIf(Trim(dtHdr.Rows(0).Item("CustomerName")) = "", "", "Customer")%>&nbsp;</td>
					<td nowrap class="BorderRight BorderBottom" width="19%">
						<%Response.Write("<a class='AncHomePage' href='javascript:OpenDetails(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("CustomerID")) & Chr(34) & ")'>" & Trim(dtHdr.Rows(0).Item("CustomerName")) & "</a>")%>
					&nbsp;</td>
			    </tr>
			    <%End If%>
			    <!--End Header------------------------------------------->

		        <tr><td colspan="4" class = "Fourpx">&nbsp;</td></tr>
		        <tr class='silver' height='20'><td colspan='4' align='center' valign='Bottom'>
		            <%  Response.Write(strHeading)  %>
		        </td></tr>
			    <tr>    
					<td  colspan='4' align="center" class='BorderLeft BorderRight'>
		                <%
		                    Dim intLoop as Integer
		                    Response.Write("<table cellspacing='0' cellpadding='3' width='100%' border='0'>")

				            '' ======== Put Column Header ================================================
				            intLoop = Iif(Trim(dtDtl.Rows(0).Item("Caption1")) <> "",1,0) _
				                + Iif(Trim(dtDtl.Rows(0).Item("Caption2")) <> "",1,0) _
				                + 2
				            Response.Write("<tr>")
				            Response.Write("<td width='1%' rowspan='2' nowrap class='silver BorderRightWhite BorderBottomWhite Bold XXSmall' align='center' valign='middle'>Sr.<br />No.</td>")
				            Response.Write("<td rowspan='2' width='25%' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall' align='center' valign='middle'>Particulars</td>")
				            If Val(dtDtl.Rows(0).Item("Rating")) = 1 Then 
    				            Response.Write("<td colspan='4' width='4%' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall' align='center' valign='middle'>Rating</td>")
				            End If
				            Response.Write("<td width='50%' colspan='" & intLoop & "' class='silver BorderBottomWhite Bold XXSmall' align='center' valign='middle' >Feedback</td>")
				            Response.Write("</tr>")

				            Response.Write("<tr>")
				            If Val(dtDtl.Rows(0).Item("Rating")) = 1 Then 
    				            Response.Write("<td width='1%' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall' align='center' valign='middle'>Critical</td>")
    				            Response.Write("<td width='1%' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall' align='center' valign='middle'>Max Marks</td>")
    				            Response.Write("<td colspan='2' width='2%' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall' align='center' valign='middle'>Marks Obtained</td>")
				            End If
				            If Trim(dtDtl.Rows(0).Item("Caption1")) <> "" Then
                                Response.Write("<td width='1%' nowrap class='silver BorderRightWhite BorderBottomWhite Bold XXSmall' align='center' valign='middle'>" & Trim(dtDtl.Rows(0).Item("Caption1")) & "</td>")
                            End if    
				            If Trim(dtDtl.Rows(0).Item("Caption2")) <> "" Then
                                Response.Write("<td width='1%' nowrap class='silver BorderRightWhite BorderBottomWhite Bold XXSmall' align='center' valign='middle'>" & Trim(dtDtl.Rows(0).Item("Caption2")) & "</td>")
                            End if    
		                    Response.Write("<td width='20%'  class='silver BorderRightWhite BorderBottomWhite Bold XXSmall' align='center' valign='middle'>Comments</td>")
		                    Response.Write("<td width='20%'  class='silver BorderBottomWhite Bold XXSmall' align='center' valign='middle'>Corrective<br />Action Plan</td>")
				            Response.Write("</tr>")
        				    '' ===========================================================================

				            '' ======== Put Details ======================================================
				            For intLoop = 0 To dtQues.Rows.Count - 1
				                Response.Write("<tr>")
				                ' S No.
				                Response.Write("<td width='1%' nowrap align='center' valign='top' class='questions BorderLeft BorderRight BorderBottom XXSmall'>" & intLoop+1 & "." & "&nbsp;</td>")
        				        
				                ' Description
				                Response.Write("<td align='left' valign='top' class='questions BorderRight BorderBottom XXSmall'>")
				                Response.Write("" & Replace(Trim(dtQues.Rows(intLoop).Item("QuesDescr")), "'", "&#39;"))
		                        Response.Write("<input id='hdQuesRowID' name='hdQuesRowID' type='hidden' value='" & Trim(dtQues.Rows(intLoop).Item("QuesRowID")) & "'>")
				                Response.Write("<input id='hdpRowID' name='hdpRowID' type='hidden' value='" & Trim(dtQues.Rows(intLoop).Item("pRowID")) & "'>")
				                Response.Write("&nbsp;</td>")

			                    If Val(dtDtl.Rows(0).Item("Rating")) = 1 Then 
			                        ' Critical
		                            Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
		                            If dtQues.Rows(intLoop).Item("Critical") = 1 Then
		                                Response.Write("&nbsp;<img alt ='Tick' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed) & "'  />")
		                            End If
		                            '' Response.Write("<input type='checkbox' id='chkCritical' disabled " & IIf(Val(dtQues.Rows(intLoop).Item("Critical")) = 0, "", "Checked") & " value='" & Trim(dtQues.Rows(intLoop).Item("QuesRowID")) & "' />")
		                            Response.Write("<input type='hidden' name='hdCritical' id='hdCritical' value='" & dtQues.Rows(intLoop).Item("Critical") & "' />")
		                            Response.Write("&nbsp;</td>")
            			            
			                        ' MaxMarks
			                        Response.Write("<td width='1%' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
			                        Response.Write("<input type='text' name='txtMaxMarks' id='txtMaxMarks' readonly class='InputNoBorder XXSmall' value ='" & Format(dtQues.Rows(intLoop).Item("MaxMarks"),"##0") & "' style='Width:40px; text-align :center' />")
			                        Response.Write("</td>")

				                    ' Applicable
				                    Response.Write("<td width='1%' nowrap align='center' valign='top' class='BorderRight BorderBottom XXSmall' >")
				                    Response.Write("<Select name='cboApp' id='cboApp' " & IIf(intMode > 0, " onChange='CalcCboChange(" & intLoop & ")' ", " disabled ") & " style='width:50px; height:18' class='XXSmall'>")
				                    Response.Write("<option value='0' " & IIf(Val(dtQues.Rows(intLoop).Item("Applicable")) = 0, " selected ", "") & ">Yes</option>")
				                    Response.Write("<option value='1' " & IIf(Val(dtQues.Rows(intLoop).Item("Applicable")) = 1, " selected ", "") & ">No</option>")
				                    Response.Write("<option value='2' " & IIf(Val(dtQues.Rows(intLoop).Item("Applicable")) = 2, " selected ", "") & ">N/A</option>")
				                    Response.Write("</select>")
				                    Response.Write("&nbsp;</td>")

		                             ' Obtained Marks
		                            Response.Write("<td width='1%' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
		                            Response.Write("<input type='text' name='txtObtainedMarks' id='txtObtainedMarks' class='InputNoBorder XXSmall' " & IIf(intMode > 0, " onchange='CalcMarksObtained()' ", " readonly ") & " " & IIf(Val(dtQues.Rows(intLoop).Item("Applicable")) = 2, " disabled ", "") & " value ='" & Format(dtQues.Rows(intLoop).Item("ObtainedMarks"), "##0") & "' maxlength='4' style='Width:40px; text-align :center' />")
		                            Response.Write("</td>")
        			            End If

	                            '  Info 1
				                If dtDtl.Rows(0).Item("Caption1") <> "" Then
		                            Response.Write("<td width='1%' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
		                            Response.Write("<input type='text' name='txtInfo1' id='txtInfo1' class='InputNoBorder XXSmall' " & IIf(intMode > 0, " onchange='CalcTotalInfo(document.Form1.txtInfo1,document.Form1.txtTotalInfo1)' ", " readonly ") & " value ='" & Val(dtQues.Rows(intLoop).Item("Info1")) & "' maxlength='4' style='Width:40px; text-align :right' />")
		                            Response.Write("</td>")
		                        End if
        		                
		                        ' Info 2
		                        If dtDtl.Rows(0).Item("Caption2") <> "" Then    
			                        Response.Write("<td width='1%' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
			                        Response.Write("<input type='text' name='txtInfo2' id='txtInfo2' class='InputNoBorder XXSmall' " & IIf(intMode > 0, " onchange='CalcTotalInfo(document.Form1.txtInfo2,document.Form1.txtTotalInfo2)' ", " readonly ") & " value ='" & Val(dtQues.Rows(intLoop).Item("Info2")) & "' maxlength='4' style='Width:40px; text-align :right' />")
			                        Response.Write("</td>")
			                    End if
			                    
				                 ' Comments
		                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
		                        Response.Write("<TEXTAREA id='txtComments' name='txtComments' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder XXSmall' rows='3' style='width:98%; text-align :left' onblur='javascript:CheckTextAreaLength(this,2000)' >" & Replace(Trim(dtQues.Rows(intLoop).Item("Comments")), "'", "&#39;") & "</TEXTAREA>")
				                Response.Write("</td>")
        				        
				                 ' Remarks
		                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
		                        Response.Write("<TEXTAREA id='txtRemarks' name='txtRemarks' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder XXSmall' rows='3' style='width:98%; text-align :left' onblur='javascript:CheckTextAreaLength(this,2000)' >" & Replace(Trim(dtQues.Rows(intLoop).Item("Remarks")), "'", "&#39;") & "</TEXTAREA>")
				                Response.Write("</td>")
        				        			        
				                Response.Write("</tr>")
        				        
				            Next
        				    '' ===========================================================================

        				    '' ===== Footer ==============================================================
			                Response.Write("<tr>")
			                Response.Write("<td width='1%' nowrap align='center' valign='top' class='questions BorderLeft BorderBottom XXSmall'>&nbsp;</td>")
			                Response.Write("<td nowrap align='left' valign='top' class='questions BorderRight BorderBottom Bold XXSmall'>&nbsp;Summary&nbsp;</td>")

		                    If Val(dtDtl.Rows(0).Item("Rating")) = 1 Then 
		                        ' Critical / MaxMarks
		                        Response.Write("<td colspan='2' width='2%' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
		                        Response.Write("<input type='text' name='txtTotalMaxMarks' id='txtTotalMaxMarks' readonly class='InputNoBorder Bold XXSmall' value='" & Format(dtDtl.Rows(0).Item("TotalMaxMarks"),"##0") & "' style='Width:60px; text-align :right' />")
		                        Response.Write("</td>")
        			            
	                             ' Applicable / Obtained Marks
		                        Response.Write("<td colspan='2' width='2%' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
		                        Response.Write("<input type='text' name='txtTotalObtMarks' id='txtTotalObtMarks' readonly class='InputNoBorder Bold XXSmall' value='" & Format(dtDtl.Rows(0).Item("TotalObtMarks"),"##0") & "' style='Width:60px; text-align :right' />")
		                        Response.Write("</td>")
    			            End If

                            '  Info 1
			                If dtDtl.Rows(0).Item("Caption1") <> "" Then
	                            Response.Write("<td width='1%' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
		                        Response.Write("<input type='text' name='txtTotalInfo1' id='txtTotalInfo1' readonly class='InputNoBorder Bold XXSmall' value='" & Format(dtDtl.Rows(0).Item("TotalInfo1"),"##0") & "' style='Width:40px; text-align :right' />")
	                            Response.Write("</td>")
	                        End if
    		                
	                        ' Info 2
	                        If dtDtl.Rows(0).Item("Caption2") <> "" Then    
		                        Response.Write("<td width='1%' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
		                        Response.Write("<input type='text' name='txtTotalInfo2' id='txtTotalInfo2' readonly class='InputNoBorder Bold XXSmall' value='" & Format(dtDtl.Rows(0).Item("TotalInfo2"),"##0") & "' style='Width:40px; text-align :right' />")
		                        Response.Write("</td>")
		                    End if
		                    
			                 ' Comments
			                Response.Write("<td colspan='2' nowrap align='left' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;</td>")
			                Response.Write("</tr>")
        				    '' ===========================================================================
        				        
		                    Response.Write("</table>")   
            				
			            %>
					</td>
			    </tr>
                <tr><td class='FourPX' colspan='2'>&nbsp;</td></tr>

			    <tr>
				    <td colspan="3" class="BorderPageBottom silver XXSmall Italic" height="20">&nbsp;<%=strAuditLog%>&nbsp;</td>
				    <td nowrap align="Right" class="BorderPageBottom silver XXSmall" height="20">&nbsp;<a class='ancHomePage' href="#Top">Top</a></td>
			    </tr>	
		    </table>
		    <input type="hidden" name="hdSectionID" id="hdSectionID" value="<%=strSectionID%>" />
            <input type="hidden" name="hdFormValues" id="hdFormValues" />		    
		</form>
	</body>
</html>
