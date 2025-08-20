<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.PMActivityEntry" CodeFile="PMActivityEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPMActivityEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pLoad()" style="margin:0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
 
        function Close()
            {
	            window.close();
            }
        
        //function to compare date difference
        
        function CompareProjectDates(obj)
            {
            var object=obj;
            var format=<%=intDtFormat %>;
            var Temp;
            var Temp1;
            checkDate(object,format,0);
            if(obj==null) return;
            if(document.Form1.txtPrjStartDt.value != "" && obj.value != "")
                {
                  Temp=compareDate(obj.value,document.Form1.txtPrjStartDt.value,format)
                        if(Temp == -1 )
                            {
                            if(obj.name == "txtPrjEndDt")
                                {
                                  alert("End Date can't be smaller than Start Date");
                                  obj.value="";
                                }
                            else
                                {
                                 alert("Completion Date can't be smaller than End Date");
                                 obj.value="";
                                }
                            return ;
                            } 
                       else if(Temp == 0 )
                            {  
                             if(document.Form1.txtPrjEndDt.value != "")
                              { 
                                Temp1= compareDate(obj.value,document.Form1.txtPrjEndDt.value,format) 
                                if (Temp1 == 1)
                                   {
                                    alert("Start Date can't be greater than End Date");
                                    obj.value="";
                                    return;
                                   }
                              }
                              if (document.Form1.txtPrjCompleteDt.value != "")
                               {
                                 Temp1= compareDate(obj.value,document.Form1.txtPrjCompleteDt.value,format) 
                                 if(Temp1 == 1)
                                    {
                                     alert("Start Date can't be greater than Completion Date");
                                     obj.value="";
                                     return;
                                    }
                               }
                            }
                }
            
            }
        function CompareDates(obj,index)
            {
            var object=obj;
            var index=index;
            var format=<%=intDtFormat %>;
            var Temp;
            checkDate(object,format,0);
            if(document.Form1.txtStartDt.length == null) 
                {
                if (document.Form1.txtStartDt.value  != "")
                    {
                     if (obj.value  != "")
                      Temp=compareDate(obj.value,document.Form1.txtStartDt.value,format)
                        if(Temp == -1 )
                            {
                            if(obj.name="txtEndDt")
                                {
                                alert("End Date can't be smaller than Start Date");
                                obj.value="";
                                return ;
                                }
                            else
                                {
                                alert("Completion Date can't be smaller than Start Date");
                                obj.value="";
                                return ;
                                }
                            } 
                    }
                }
           else
               if (document.Form1.txtStartDt[index].value  != "")
                    {
                    if (obj.value  != "")
                    {
                    Temp=compareDate(obj.value,document.Form1.txtStartDt[index].value,format)
                        if(Temp == -1 )
                            {
                                if(obj.name=="txtEndDt" )
                                    {
                                        alert("End Date can't be smaller than Start Date");
                                        obj.value="";
                                        return ;
                                    }
                               else
                                    {
                                        alert("Completion Date can't be smaller than Start Date");
                                        obj.value="";
                                        return ;
                                    }
                            }
                        if(Temp == 0)
                            {
                            
                            }
                    }
                        
                    }
            }
       
        function GetOptionValue()
            {

                if(document.Form1.rdActType[0].checked)
		            document.Form1.hdActType.value=0;
		        else 
		            document.Form1.hdActType.value=1;
		        
		        if ('<%=trim(strpRowID)%>' != '')
		            {
		                if (document.Form1.rdActType[0].checked)    
		                    {
		                        tbl1.style.visibility ="hidden"
		                        tbl2.style.visibility =""
		                    }    
		                else
		                    {
		                        tbl1.style.visibility =""
		                        tbl2.style.visibility ="hidden"
		                    }
		                    
		            }
		        
		    }
        
        function GroupCboChange()
            {
                //alert(document.Form1.cboGrpAct.value);
                if (document.Form1.cboGrpAct.value != "")
                    {
                        document.Form1.txtGroupActivity.disabled = true;
                    }
                else 
                    {
                        document.Form1.txtGroupActivity.disabled = false;
                    }   
            }
        function VendorChkSelect(jIndex)
            {
                if (document.Form1.hdpRowID == null) return;
                
                if (document.Form1.hdpRowID.length == null)
                    {
                        if (document.Form1.chkSelect.checked == false) 
                            {
                                document.Form1.txtStartDt.value = ""
                                document.Form1.txtEndDt.value = ""
                                document.Form1.txtCompleteDt.value = "" 
                            }
                    }
                else
                    {
                        if (document.Form1.chkSelect[jIndex].checked == false) 
                            {
                                document.Form1.txtStartDt[jIndex].value = ""
                                document.Form1.txtEndDt[jIndex].value = ""
                                document.Form1.txtCompleteDt[jIndex].value = "" 
                            }
                    }    
            }
                
        //Date Calnder Function
        function MyShowCalendar(txtFld,jIdx)
		    {
	            if(txtFld == null)  return ;
	            
	            if(txtFld.length== null) 
	                        txtFld = txtFld ;
	                else txtFld = txtFld + '['+jIdx+']' ;

                ShowCalendar('D',txtFld,'../Helps/');    
		    }
		 // ------------------------------
		
		function checkAll()
		    {
			    var I ;		
			    if(document.Form1.chkSelect == null) return;
			    if (document.Form1.chkSelect.length == undefined)
			            {
					    document.Form1.chkSelect.checked = document.Form1.chkAll.checked;
					    if (document.Form1.chkSelect.checked==false)
					       {
					            document.Form1.txtAllStartDt.value=""
					            document.Form1.txtAllEndDt.value=""
					            document.Form1.txtAllCompleteDt.value = ""
					            document.Form1.txtStartDt.value = ""
                                document.Form1.txtEndDt.value = ""
                                document.Form1.txtCompleteDt.value = ""
                           } 
					    }
			    else					
				    for (I=0;I<document.Form1.chkSelect.length;I++)
					    {
					    document.Form1.chkSelect(I).checked = document.Form1.chkAll.checked;
					    if (document.Form1.chkSelect(I).checked==false)
					       {
					            document.Form1.txtAllStartDt.value=""
					            document.Form1.txtAllEndDt.value=""
					            document.Form1.txtAllCompleteDt.value = ""
					            document.Form1.txtStartDt[I].value = ""
                                document.Form1.txtEndDt[I].value = ""
                                document.Form1.txtCompleteDt[I].value = ""
                           } 
					    }
           }  
		
		//function for start date
		 
		function CompareStartDate(obj,index)
            { 
            var object=obj;
            var index=index;
            var format=<%=intDtFormat %>;
            var Temp;
            var Temp2;
            checkDate(object,format,0);
             if(document.Form1.txtStartDt==null) return;
             if(obj.value != "")
             if(document.Form1.txtStartDt.length == null) 
                {
                if(document.Form1.txtEndDt.value != "")
                    {
                    Temp=compareDate(obj.value,document.Form1.txtEndDt.value,format)
                        {
                        if(Temp==1)
                            {
                            alert("Start Date can't be Greater than End Date");
                            obj.value="";
                            return;
                            }
                        }
                    }
                if(document.Form1.txtCompleteDt.value != "")
                    {
                    Temp=compareDate(obj.value,document.Form1.txtCompleteDt.value,format)
                        {
                        if(Temp==1)
                            {
                            alert("Start Date can't be Greater than Complete Date");
                            obj.value="";
                            return;
                            }
                        }
                    }
                }
            else
                {
                    if(document.Form1.txtEndDt[index].value != "")
                        {
                        Temp=compareDate(obj.value,document.Form1.txtEndDt[index].value,format)
                            {
                            if(Temp==1)
                                {
                                alert("Start Date can't be Greater than End Date");
                                obj.value="";
                                return;
                                }
                            }
                        }
                    if(document.Form1.txtCompleteDt[index].value != "")
                        {
                        Temp=compareDate(obj.value,document.Form1.txtCompleteDt[index].value,format)
                            {
                            if(Temp==1)
                                {
                                alert("Start Date can't be Greater than Completion Date");
                                obj.value="";
                                return;
                                }
                            }
                        }
                
                  }
                }
		 
		function CopyDateToALL(obj,fldID)         	
		    {   
		   
		         var format=<%=intDtFormat %>;
		         var Temp ;
		         var Temp1;   
		        
		        if(fldID == null)  return ;
		        checkDate(obj,1,0);
		        //alert(document.Form1.txtAllStartDt.value);
		         if (document.Form1.txtAllStartDt.value  != "" && obj.value != "")
		            {//alert("ashish");
		            Temp=compareDate(obj.value,document.Form1.txtAllStartDt.value,format)
		             if(Temp == -1 )
		                {
		                if(obj.name=="txtAllCompleteDt")
		                 {
		                  alert("Completion Date can't be smaller than Start Date");
		                  obj.value="";
		                 }
		                else 
		                  {
	                        alert("End Date can't be smaller than Start Date");
	                        obj.value="";
		                  }    
		                return false ;
		                } 
		            }
		    if (obj.value!= "")
                if(fldID.length== null) 
                    {
                    if (document.Form1.chkSelect.checked == true) 
                    if  (fldID.value=="")
                        {
                        Temp1=compareDate(obj.value,document.Form1.txtStartDt.value,format)
                        if (Temp1==-1)
                            if(obj.name=="txtAllCompleteDt")
                                {
                                //alert("Completion Date can't be smaller than Start Date")
                                document.Form1.txtStartDt.value="";
                                return;
                                }
                            else
                                {
                                //alert("End Date can't be smaller than Start Date");
                                document.Form1.txtStartDt.value="";
                                return;
                                }
                       else  fldID.value = obj.value;
                       
                         //start Date
	                        if(obj.name == "txtAllStartDt")
	                            {
	                           
	                            if(document.Form1.txtEndDt.value!= "")
	                                {
	                               
	                                Temp2=compareDate(obj.value,document.Form1.txtEndDt.value,format)
	                                if(Temp2==1)
	                                    {
	                                   // alert("Start Date can't be greater than End Date");
	                                    document.Form1.txtStartDt.value="";
	                                    }
	                                else
	                                    {
	                                    fldID.value = obj.value;
	                                    }
	                                }
	                            }
                         }
                    }
		            
		        else
		            for (j=0;j<fldID.length;j++)
		                {   
		                   
	                            
	                        if (document.Form1.chkSelect[j].checked == true ) 
	                        if  (fldID[j].value=="")
	                          { 
	                            Temp1=compareDate(obj.value,document.Form1.txtStartDt[j].value,format)
	                            //alert(Temp1);
	                            if(Temp1==-1)
	                               if(obj.name == "txtAllCompleteDt")
	                                    {
	                                     //alert("Completion Date can't be smaller than Start Date");
	                                     fldID[j].value="";
	                                   
	                                    }
	                               else
	                                    {
	                                 //    alert("End Date can't be smaller than Start Date");
	                                     fldID[j].value="";
	                                    }
	                             else  fldID[j].value = obj.value;
	                       
	                           //start Date
	                        if(obj.name == "txtAllStartDt")
	                            {
	                           
	                            if(document.Form1.txtEndDt[j].value!= "")
	                                {
	                               
	                                Temp2=compareDate(obj.value,document.Form1.txtEndDt[j].value,format)
	                                if(Temp2==1)
	                                    {
	                                   // alert("Start Date can't be greater than End Date");
	                                    document.Form1.txtStartDt[j].value="";
	                                    }
	                                else
	                                    {
	                                    fldID[j].value = obj.value;
	                                    }
	                                }
	                            }
	                        }
	                      }
		             }
		
		function SaveVendorDetails()
		    {
		        var f=document.Form1 ;
			    var i, strVendDetail='';
    			
    			if (document.Form1.hdpRowID == null) return true;

    			if (document.Form1.hdpRowID.length == null) 
	                    {
		                    strVendDetail = f.hdpRowID.value + 
			                    '|' + f.hdVendorRowID.value +
			                    '|' + f.hdVendorDescr.value +
			                    '|' + ((f.chkSelect.checked) ? 1 : 0) +
			                    '|' + f.txtStartDt.value +
			                    '|' + f.txtEndDt.value +
			                    '|' + f.txtCompleteDt.value ; 
	                    }
	                else
		                {	
			                for(i=0;i<document.Form1.hdpRowID.length;i++)
			                    {
				                    strVendDetail = strVendDetail  + ((strVendDetail=='') ? "" : "~") +
				                        f.hdpRowID[i].value + 
			                            '|' + f.hdVendorRowID[i].value +
			                            '|' + f.hdVendorDescr[i].value +
			                            '|' + ((f.chkSelect[i].checked) ? 1 : 0) +
			                            '|' + f.txtStartDt[i].value +
			                            '|' + f.txtEndDt[i].value +
			                            '|' + f.txtCompleteDt[i].value ; 
			                    
			                    }
	                    }
	            //alert(strVendDetail);        
		        f.hdVendorDetail.value= strVendDetail;	
		    	return true; 	
			}
		
		//---Form Submit --------------------------------------------------------    
        function callSubmit()
            {
                if(IsBlank(document.Form1.txtActivity.value) )
                    {
                        alert("Activity can't be Blank!!!");
                        document.Form1.txtActivity.focus();
                        return false;
                    }
                
                if(!SaveVendorDetails()) return false;
                
                return true;          
            }
        //-----------------------------------------------------------------------        
                
        //---pLoad --------------------------------------------------------------        
        function pLoad()
		    {
		        if(<%=Iif(blnRefresh,1,0)%>==1 && window.opener != null) 
		            {
		                if(window.opener.document.Form1 != null && window.opener.document.Form1.btnSubmit != null)
							{
								window.opener.document.Form1.btnSubmit.click();
							}	
					}
		        
//		        if ('<%=trim(strpRowID)%>' != '')
//		            {
//		                if (document.Form1.rdActType != null)
//		                {
//		                    if (document.Form1.hdActType.value == 0)        
//		                        {
//		                            tbl1.style.visibility ="hidden"
//		                            tbl2.style.visibility =""
//		                        }
//		                    else
//		                        {
//		                            tbl1.style.visibility =""
//		                            tbl2.style.visibility ="hidden"
//		                        }
//		                }
//		            }
//		        else    
//		            {
//		                tbl1.style.visibility ="hidden"
//		                tbl2.style.visibility ="hidden"
//		                
//		            }		        		            
                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(900, screen.availHeight - 20, true);" & vbNewLine)
	                End If
                %>
			}
		//-----------------------------------------------------------------------        	
        </script>
    </div>
		<form id='Form1' method='post' runat='server'>
	    <!--============== PM Header =================================================-->
			<table cellpadding='2' cellspacing='0' width='100%' border='0'>
				<tr class='GroupHead' style="height:22">
					<td nowrap align='left' colspan='3'>
					    <a id='Top' class='GroupHead'>&nbsp;
					    <%=iif(Trim(dtHdr.Rows(0).Item("TeamID"))="","Product Development Group - Activity",Trim(dtHdr.Rows(0).Item("Team")) & " - Activity") %>
					    </a>
					</td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
					</td>
				</tr>
                <!--Error Msg & Update Button----------------->
				<tr style="height:26">
					    <td align="left" colspan="2" valign="top" class="BorderLeft BorderBottom">
						    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
	        			</td>				    
					    <td align="right" colspan="2" nowrap class="BorderRight BorderBottom">&nbsp;
						    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72'/>
						</td>
			    </tr>
			    <!-------------------------------------------->
			    
			    <!--Project & Date --------------------------->
			    <tr>
				    <td class="BorderLeft BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Project&nbsp;</td>
				    <td class="BorderRight BorderBottom" style="width :48%">
				        <%Response.Write("<input type='text' id='txtProject' name='txtProject' class='InputNoBorder Bold' readonly value='" & Replace(Trim(dtHdr.Rows(0).Item("ProjectDescr")), "'", "&#39;") & "' style='width: 100%'/>")%>
				    </td>
				    
				    <td class="BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Date&nbsp;</td>
				    <td class="BorderRight BorderBottom" style="width :48%" >
				        <%Response.Write("<input id='txtCDate' name='txtCDate' type='text' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CreationDate"), intDtFormat) & "' readonly class='InputNoBorder' style='width:90%' TabIndex='4'/>")%>
				    </td>
				</tr>
				<!-------------------------------------------->
				
			    <!--Existing Group activity & Activity Type--->
			    <tr>
				    <td class="BorderLeft BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Existing Group Activity&nbsp;</td>
				    <td class="BorderRight BorderBottom" style="width :48%">
				        <asp:DropDownList id="cboGrpAct" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="1" onchange="GroupCboChange()"></asp:DropDownList>
				    </td>
				    
				    <td class="BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Activity Type&nbsp;</td>
				    <td class="BorderRight BorderBottom" style="width :48%" >
				    <%
				        Response.Write("<input type='radio' id='rdActType' style='width:50px' value='0' name='rdActType' " & IIf(Val(dtActivity.Rows(0).Item("ActivityType")) = 0, " checked ", "") & " " & IIf(intMode > 0 And Trim(strpRowID) = "", "", " disabled ") & " onclick='GetOptionValue()' TabIndex='2' />Project&nbsp;")
				        Response.Write("<input type='radio' id='rdActType' style='width:50px' value='1' name='rdActType' " & IIf(Val(dtActivity.Rows(0).Item("ActivityType")) = 1, " checked ", "") & " " & IIf(intMode > 0 And Trim(strpRowID) = "", "", " disabled ") & " onclick='GetOptionValue()' TabIndex='3' />Vendor&nbsp;")
				        Response.Write("<input type='hidden' id='hdActType' name='hdActType' value = '" & Val(dtActivity.Rows(0).Item("ActivityType")) & "' >")
				    %>
				    </td>
				</tr>
				<!-------------------------------------------->
				
				<!--Group Activity & Activity----------------->
				<tr>    
				   <td class="BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Group Activity</td>
					<td class="BorderRight BorderBottom" style="width :48%" >
						<textarea id='txtGroupActivity' name='txtGroupActivity' rows='3' cols='20' class='InputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,500)' tabindex='4' <%=iif(intMode=0 Or Trim(strpRowID) <> ""," readOnly ", "")%>><%=Replace(Trim(dtActivity.Rows(0).Item("GroupActivity")), "'", "&#39;")%></textarea>
					</td> 
					
					<td class="BorderRight BorderBottom questions" nowrap="nowrap" valign="middle" width="2%" style="font-size :x-small ">&nbsp;Activity<sup>*</sup>&nbsp;</td>
				    <td class="BorderRight BorderBottom" style="width :48%" >
				        <textarea id='txtActivity' name='txtActivity' rows='3' cols='20' class='InputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,500)' tabindex='5' <%=iif(intMode > 0 And Trim(strpRowID) = "", ""," readOnly ")%>><%=Replace(Trim(dtActivity.Rows(0).Item("ActivityDesc")), "'", "&#39;")%></textarea>
				    </td>
				</tr>
				<!-------------------------------------------->
				<tr>
				    <td colspan="4" class='FourPX'>&nbsp;</td>
			    </tr>	
    		</table>
    		<%if Trim(strpRowID) <> ""  Then %>
    		<%If Val(dtActivity.Rows(0).Item("ActivityType")) = 0 Then%>
    		    <table cellpadding='2' cellspacing='0' width='100%' border='0' id='tbl2'>
    		        <tr class="silver" style="height:22">
		                <!--Date(s) -------------------------------->
		                <td nowrap align="left" valign='middle' colspan="6" class='BorderTopSilver BorderLeft BorderRight'>&nbsp;
		                    <a id="Dates" class="questions Bold SmallCaps" href="#Top">Date(s)</a>
		                </td>
		                <!-------------------------------------------->
		             </tr>  
		             <tr>
		                <%
				                                                       Response.Write("<td nowrap align='center' valign='middle' class='BorderTop BorderLeft BorderBottom questions Bold ' style='width :10%'>Start Date</td>")
				                                                       Response.Write("<td nowrap align='left' valign='middle' class='BorderTop BorderLeft BorderBottom questions  ' style='width :20%'>")
				                                                       Response.Write("<input id='txtPrjStartDt' name='txtPrjStartDt' type='text' maxLength='10' value= '" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(0).Item("StartDate"), intDtFormat) & "'  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='font-size:xx-small;width:80%;' onblur='CompareProjectDates(this)' TabIndex='11'>")
		                    If intMode > 0 Then Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtPrjStartDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelpPrj' >")
				                                                       Response.Write("</td>")
				                                                       Response.Write("<td nowrap align='center' valign='middle' class='BorderTop BorderLeft BorderBottom questions Bold ' style='width :10%'>End Date</td>")
				                                                       Response.Write("<td nowrap align='left' valign='middle' class='BorderTop BorderLeft BorderBottom questions  ' style='width :20%'>")
				                                                       Response.Write("<input id='txtPrjEndDt' name='txtPrjEndDt' type='text' maxLength='10' value= '" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(0).Item("EndDate"), intDtFormat) & "'  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='font-size:xx-small;width:80%;' onblur='CompareProjectDates(this)' TabIndex='11'>")
		                    If intMode > 0 Then Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtPrjEndDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelpPrj' >")
				                                                       Response.Write("</td>")
				                                                       Response.Write("<td nowrap align='center' valign='middle' class='BorderTop BorderLeft BorderBottom questions Bold ' style='width :10%'>Completion Date</td>")
				                                                       Response.Write("<td nowrap align='left' valign='middle' class='BorderTop BorderLeft BorderRight BorderBottom questions  ' style='width :30%'>")
		                    Response.Write("<input id='txtPrjCompleteDt' name='txtPrjCompleteDt' type='text' maxLength='10' value= '" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(0).Item("CompletionDate"), intDtFormat) & "'  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='font-size:xx-small;width:80%;' onblur='CompareProjectDates(this)' TabIndex='11'>")
		                    If intMode > 0 Then Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtPrjCompleteDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelpPrj' >")
		                    Response.Write("</td>")
		                %>
		             </tr>
		             
		        </table>    
    		<%Else%>
    		    <table cellpadding='2' cellspacing='0' width='100%' border='0' id='tbl1'>
    		    <tr class="silver" style="height:24">
		            <!--Vendor(s) -------------------------------->
		            <td nowrap align="left" valign='middle' colspan="5" class='BorderTopSilver BorderLeftSilver BorderRightSilver'>&nbsp;
		                <a id="Vendor" class="questions Bold SmallCaps" href="#Top">Vendor(s)</a>
		            </td>
		            <!-------------------------------------------->
		         </tr>  
		         	         
		         <%
		         Dim intLoop as Integer 
		         
		            If Not IsNothing(dtVendorAct) Then
		                
		                Response.Write("<tr class='silver' style='height:24'>")
		                Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall Bold ' style='width :60%'>Vendor</td>")
		                Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall Bold ' style='width :10%'>Select")
		                Response.Write("<br /><input type=checkbox id=chkAll name=chkAll " & iif(intMode<>0,"","disabled") & " value='0' onclick='checkAll()'></td>")
		                Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall Bold ' style='width :10%'>Start Date")
		                Response.Write("<br /><input id='txtAllStartDt' name='txtAllStartDt' type='text' maxLength='10' value= ''  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='font-size:xx-small;width:80px;'" & iif(dtVendorAct.Rows.Count>0,"onblur='CopyDateToALL(this,txtStartDt)'","")& "  TabIndex='11'>")
		                 If intMode > 0 Then Response.Write("&nbsp;<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtAllStartDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp2' >")
                        Response.Write("</td>")
		                Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall Bold ' style='width :10%'>End Date")
		                Response.Write("<br /><input id='txtAllEndDt' name='txtAllEndDt' type='text' maxLength='10' value= ''  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='font-size:xx-small;width:80px;'"& iif(dtVendorAct.Rows.Count>0,"onblur='CopyDateToALL(this,txtEndDt)'","")& "  TabIndex='11'>")
		                 If intMode > 0 Then Response.Write("&nbsp;<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtAllEndDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp3' >")
                        Response.Write("</td>")
		                Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall Bold  BorderRightSilver' style='width :10%'>Completion Date")
		                Response.Write("<br /><input id='txtAllCompleteDt' name='txtAllCompleteDt' type='text' maxLength='10' value= ''  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='font-size:xx-small;width:80px;'" & iif(dtVendorAct.Rows.Count>0,"onblur='CopyDateToALL(this,txtCompleteDt)'","")& "  TabIndex='11'>")
		                 If intMode > 0 Then Response.Write("&nbsp;<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtAllCompleteDt','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp4' >")
                        Response.Write("</td>")
		                Response.Write("</tr>")
		         
		                for intLoop = 0 to dtVendorAct.Rows.Count -1
		                    Response.Write("<tr >")
		                    
		                    ' -- Vendor ----------------------------------
                            Response.Write("<td align='left' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall' style='width :60%'>")
                            Response.Write(" " & Replace(Trim(dtVendorAct.Rows(intLoop).Item("VendorDescr")), "'", "&#39;") & " ")
                            Response.Write("<input type='hidden' name='hdpRowID' id='hdpRowID' value='" & dtVendorAct.Rows(intLoop).Item("pRowID") & "' />")
                            Response.Write("<input type='hidden' name='hdVendorRowID' id='hdVendorRowID' value='" & dtVendorAct.Rows(intLoop).Item("PTvendorRowID") & "' />")
                            Response.Write("<input type='hidden' name='hdVendorDescr' id='hdVendorDescr' value='" & Replace(Trim(dtVendorAct.Rows(intLoop).Item("VendorDescr")), "'", "&#39;") & "' />")
                            Response.Write("</td>")
                            ' --------------------------------------------
                            
                            ' -- Select ----------------------------------
                            Response.Write("<td align='center' valign='middle' class='BorderTopSilver BorderLeftSilver ' style='width :4%'>")
                            Response.Write("<input type=checkbox id=chkSelect name=chkSelect " & iif(intMode<>0,"","disabled") & " " & iif(dtVendorAct.Rows(intLoop).Item("IsSelect")=1,"checked","") & "  value='" & dtVendorAct.Rows(intLoop).Item("IsSelect") & "' onclick='VendorChkSelect(" & intLoop & ")'>")
                            Response.Write("</td>")
                            ' --------------------------------------------
                            
                            ' -- Start Date-------------------------------
                            Response.Write("<td align='left' valign='middle' class='BorderTopSilver BorderLeftSilver ' style='width :12%'>")
		                     Response.Write("<input id='txtStartDt' name='txtStartDt' type='text' maxLength='10' value= '" & CommonFxn.DateCheck.DateToString(dtVendorAct.Rows(intLoop).Item("StartDate"), intDtFormat) & "'  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='font-size:xx-small;width:80px;' onblur='CompareStartDate(this," & intLoop &")' TabIndex='11'>")
		                     If intMode > 0 Then Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:MyShowCalendar('txtStartDt'," & intLoop & ") alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
                            Response.Write("&nbsp;</td>")
                            ' --------------------------------------------
                            
                            ' -- End Date---------------------------------
                            Response.Write("<td align='left' valign='middle' class='BorderTopSilver BorderLeftSilver ' style='width :12%'>")
                            Response.Write("<input id='txtEndDt' name='txtEndDt' type='text' maxLength='10' value= '" & CommonFxn.DateCheck.DateToString(dtVendorAct.Rows(intLoop).Item("EndDate"), intDtFormat) & "'  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='font-size:xx-small;width:80px;' onblur='CompareDates(this," & intLoop & ")' TabIndex='11'>")
		                     If intMode > 0 Then Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:MyShowCalendar('txtEndDt'," & intLoop & ") alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
                            Response.Write("&nbsp;</td>")
                            ' --------------------------------------------
                            
                            ' -- Completion Date -------------------------
                            Response.Write("<td align='left' valign='middle' class='BorderTopSilver BorderLeftSilver BorderRightSilver' style='width :12%'>")
		                     Response.Write("<input id='txtCompleteDt' name='txtCompleteDt' type='text' maxLength='10' value= '" & CommonFxn.DateCheck.DateToString(dtVendorAct.Rows(intLoop).Item("CompletionDate"), intDtFormat) & "'  " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='font-size:xx-small;width:80px;' onblur='CompareDates(this," & intLoop & ")' TabIndex='11'>")
		                     If intMode > 0 Then Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:MyShowCalendar('txtCompleteDt'," & intLoop & ") alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
                            Response.Write("&nbsp;</td>")
                            ' --------------------------------------------
                            Response.Write("</tr >")
    		            next
		                Response.Write("<tr>")
		                Response.Write("<td colspan='5' class='FourPX BorderTopSilver'>&nbsp;</td>")
		                Response.Write("</tr>")
		            End if
		         %>
		         </table> 
    		<%End if %>
    		<%End If%>       
    		
    		<input type='hidden' id='hdPMRowID' name='hdPMRowID' value='<%=strpRowID%>' />
    		<input id="hdVendorDetail" type="hidden" name="hdVendorDetail" />
    	</form>
	</body>
</html>
