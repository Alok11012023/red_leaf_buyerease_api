<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.EmployeeDetails" CodeFile="EmployeeDetails.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEmployeeDetails" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
		<link href="../../Styles.css" rel="stylesheet" type="text/css" />
</head>
	<body onload='pload()' style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
		
		function callSubmit()
	            {  
                    if (document.Form1.hdAmmount != null ) 
                    {
                        if (! SaveEntitlementPerks()) return false;
    	            }  
    	            if(! checkValues())
    	            {
    	                return false;
    	            }
    	            if(!SaveEarnings())
    	            {
    	                return false;
    	            }
    	            if(!SaveDeductions())
    	            {
    	                return false;
    	            }
    	            if(!SaveLeave())
    	            {
    	                return false;
    	            }
                    Savefamily();
	                return true;
	            } 	   
	    
	    function callApplicable()
	    {
	        if(document.Form1.chkApplicable.checked)
	            {
	                document.Form1.txtApplicable.disabled=false;
	            }
	        else
	            {
	                document.Form1.txtApplicable.disabled=true;
	                document.Form1.txtApplicable.value=0;
	            }
	    }
	    
	    
	    function checkValues()
	    {
	        if(IsBlank(document.Form1.EmpName.value))
	        {
	            alert("Name can't be blank");
	            return false;
	        }
	        if(IsBlank(document.Form1.hdDepartment.value))
	        {
	            alert("Department can't be blank");
	            return false;
	        }
	        if(IsBlank(document.Form1.hdDesignation.value))
	        {
	            alert("Designation can't be blank");
	            return false;
	        }
	        if(IsBlank(document.Form1.Dojoin.value))
	        {
	            alert("Date of Joining can't be blank");
	            return false;
	        }
	        return true;
	        
	    }
	    
	    function CalculateEarnings()
	    {
	        var strErnings = '';
	        var strDeductions = '';
	        var strSal='';
	        var strPos='';
	        var strSalID = document.Form1.cboCategory.value;
	        var i;
	        //alert(strSalID);
	        
	        strErnings = EmployeeDetails.GetEarnings(strSalID).value;	  
	        strDeductions = EmployeeDetails.GetDeductions(strSalID).value;	
	        //alert(strDeductions);
	        
	        arrEDtl = strErnings.split("~");
	        arrDDtl = strDeductions.split("~");
	        if(document.Form1.cboCategory.value != 0)
	        {
	            for(i=0;i<arrEDtl.length-1;i++)
	            {
	                strSal = arrEDtl[i];
	                arrSal = strSal.split("|");
	                strPos = arrSal[1]
	                if(strPos == i+1)
	                {
	                    document.Form1.hdEarnings[i].value = arrSal[0];
	                    document.Form1.hdESalPosition[i].value = arrSal[1];
	                    document.Form1.hdEFld_Name[i].value = arrSal[2];
	                    document.Form1.txtEarnings[i].value = arrSal[3];
	                }
	                
	            }
	            for(i=0;i<arrDDtl.length-1;i++)
	            {
	                strSal = arrDDtl[i];
	                arrSal = strSal.split("|");
	                strPos = arrSal[1]
	                if(strPos == i+1)
	                {
	                    document.Form1.hdDeductions[i].value = arrSal[0];
	                    document.Form1.hdDSalPosition[i].value = arrSal[1];
	                    document.Form1.hdDFld_Name[i].value = arrSal[2];
	                    document.Form1.txtDeductions[i].value = arrSal[3];
	                }
	                
	            }
	        }
	        else
	        {
	           for(i=0;i<9;i++)
	           {
	                document.Form1.txtEarnings[i].value = '';
	                document.Form1.hdEarnings[i].value = '';
	                document.Form1.hdESalPosition[i].value = '';
	                document.Form1.hdEFld_Name[i].value = '';
	                
	           
	                document.Form1.txtDeductions[i].value = '';
	                document.Form1.hdDeductions[i].value = '';
	                document.Form1.hdDSalPosition[i].value = '';
	                document.Form1.hdDFld_Name[i].value = '';
	           }
	        }
	    }
	    

	    
	    function CalculateTotalLeave()
	    {
	        var strTemp = '';
	        var strLid = document.Form1.cboLeave.value;
	        	        
	        strTemp = EmployeeDetails.GetTotalLeaves(strLid).value;	     
	        arrRowFDtl = strTemp.split("|");
	        
	                
	        if(document.Form1.cboLeave.value != 0)
	        {
	            for(i=0;i<5;i++)
	            {
	                document.Form1.txtLeave[i].value = arrRowFDtl[i+1];	                
	                
//	                document.Form1.hdCF[i].value = '';
//                    document.Form1.hdYTD[i].value = '';
	            }	           
	        }
	        else
	        {
	            BlankLeave();
	        }
	    }
	    
	    function BlankLeave()
	    {
	        for(i=0;i<5;i++)
	        {
	            document.Form1.txtLeave[i].value = '';
                document.Form1.hdCF[i].value = '';
                document.Form1.hdYTD[i].value = '';
            }
	    }
	             
		function SaveEntitlementPerks()
                {
                var f=document.Form1 ;
		        var i, strEntitlementPerks='';

                if (f.hdAmmount == null) return true;
                if (f.hdAmmount.length == null )
                    {
                         strEntitlementPerks = f.hdPerkID.value+ '|' + f.hdEmpHdrID.value + 
                                '|'+f.hdAmmount.value + 
				                '|' + f.cboCalculate.value +
				                '|' + f.cboPeriod.value;
                    
                    }
                else
                    {                    
                          for(i=0;i<f.hdAmmount.length;i++)
				                {
				                //alert(f.cboCalculate[i].value);
					                strEntitlementPerks = strEntitlementPerks  + ((strEntitlementPerks=='') ? "" : "~") +
					                   f.hdPerkID[i].value + '|' + f.hdEmpHdrID[i].value + 
					                    '|' + f.hdAmmount[i].value + 
				                        '|' + f.cboCalculate[i].value +
				                        '|' + f.cboPeriod[i].value;
				                }
                    }
            f.hdsave.value= strEntitlementPerks;
                          	return true; 	
                }
                
                
                
        function SaveEarnings()
                {
                    var f=document.Form1 ;
		            var i, strEarnings='';

                    for(i=0;i<f.txtEarnings.length;i++)
                    {
                        if(f.txtEarnings[i].value != '')
                        {
	                        strEarnings = strEarnings  + ((strEarnings=='') ? "" : "~") +
	                           f.hdEarnings[i].value + '|' + f.txtEarnings[i].value + 
	                            '|' + f.txtErAmmount[i].value + '|' + f.hdESalPosition[i].value + 
	                                '|' + f.hdEFld_Name[i].value + '|' + f.hdEpRowID[i].value;
	                    }
                    }
//                    alert(strEarnings);
                    f.hdErSal.value= strEarnings;
              	    return true; 	
               }
                
        function SaveDeductions()
                {
                    var f=document.Form1 ;
		            var i, strDeductions='';

                    for(i=0;i<f.txtDeductions.length;i++)
                    {
                        if(f.txtDeductions[i].value != '')
                        {
                            strDeductions = strDeductions  + ((strDeductions=='') ? "" : "~") +
                               f.hdDeductions[i].value + '|' + f.txtDeductions[i].value + 
	                            '|' + f.txtDeAmmount[i].value + '|' + f.hdDSalPosition[i].value + 
	                                '|' + f.hdDFld_Name[i].value + '|' + f.hdDpRowID[i].value;
	                    }
                    }
//                       alert(strDeductions);
                    f.hdDeSal.value= strDeductions;
                    return true; 	
                }
                
                
        function SaveLeave()
                {
                    var f=document.Form1 ;
		            var i, strLeaves='';

                    for(i=0;i<f.txtLeave.length;i++)
                    {
                        if(f.txtLeave[i].value != '')
                        {
                            strLeaves = strLeaves  + ((strLeaves=='') ? "" : "~") +
                               f.cboLeave.value + '|' + f.txtLeave[i].value + '|' + f.hdCF[i].value + 
	                            '|' + f.hdYTD[i].value + '|' + f.hdLeavepRowID[i].value;
	                    }
                    }
                       //alert(strLeaves);
                    f.hdLeave.value= strLeaves;
                    return true; 	
                }
		
		
	    function EnableDisableControls()
	    {
	        if(document.Form1.cboPF.value == 0)
	        {
	            document.Form1.cboEmp.disabled=true;
	            document.Form1.txtNo.disabled=true;
	            document.Form1.txtNo.value="";
	            document.Form1.txtVPF.disabled=true;
	            document.Form1.txtVPF.value="0.00";
	            document.Form1.DoPF.disabled=true;
	            document.Form1.DoPF.value="";
	            document.Form1.imgHelpPF.disabled=true;
	            document.Form1.DoEPS.disabled=true;
	            document.Form1.DoEPS.value="";
	            document.Form1.imgHelpEPS.disabled=true;
	            document.Form1.DoFirst.disabled=true;
	            document.Form1.DoFirst.value="";
	            document.Form1.imgHelpFirst.disabled=true;
	            document.Form1.DoFPS.disabled=true;
	            document.Form1.DoFPS.value="";
	            document.Form1.imgHelpFPS.disabled=true;
	        }
	        else if(document.Form1.cboPF.value == 1)
	        {
	            document.Form1.txtVPF.disabled=true;
	            document.Form1.txtVPF.value="0.00";
	        
	            document.Form1.cboEmp.disabled=false;
	            document.Form1.txtNo.disabled=false;
	            document.Form1.DoPF.disabled=false;
	            document.Form1.imgHelpPF.disabled=false;	
	            document.Form1.DoEPS.disabled=false;
	            document.Form1.imgHelpEPS.disabled=false;
	            document.Form1.DoFirst.disabled=false;
	            document.Form1.imgHelpFirst.disabled=false;
	            document.Form1.DoFPS.disabled=false;
	            document.Form1.imgHelpFPS.disabled=false;            
	        }
	        else
	        {
	            document.Form1.cboEmp.disabled=false;
	            document.Form1.txtNo.disabled=false;
	            document.Form1.txtVPF.disabled=false;
	            document.Form1.DoPF.disabled=false;
	            document.Form1.imgHelpPF.disabled=false;
	            document.Form1.DoEPS.disabled=false;
	            document.Form1.imgHelpEPS.disabled=false;
	            document.Form1.DoFirst.disabled=false;
	            document.Form1.imgHelpFirst.disabled=false;
	            document.Form1.DoFPS.disabled=false;
	            document.Form1.imgHelpFPS.disabled=false;            
	        }
	    }
	    
	    function CheckBoxesClick()
	    {
	        if(document.Form1.chkEsiApplicable.checked)
	        {
	            document.Form1.txtEsiNo.disabled=true;
	            document.Form1.txtEsiNo.value="";
	            document.Form1.hdDispensary.disabled=true;
	            document.Form1.hdDispensaryID.value="";
	            document.Form1.hdDispensary.value="";
	            document.Form1.imgHelpDispensary.disabled=true;
	        }
	        else
	        {
	            document.Form1.txtEsiNo.disabled=false;
	            document.Form1.hdDispensary.disabled=false;
	            document.Form1.imgHelpDispensary.disabled=false;
	        }
	    }
	    
	          
        function Close()
	    {
		    window.close();
	    }
	    
	    
	    function FillRows()
	    {
	        //alert("Hi");
	    }

	function EditGenDef(jGenID, jMainID)
			{
			    if (jMainID == undefined) jMainID = ''
			    window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jMainID+"&pRowID=&GenTypeID=05&OptionID=301085000","_blank","toolbars=no, scrollbars, status=no, width=600, height=400");
				return;
			}
	function OpenForm(helpno,txtFld,txtIDFld)
	    {
		    var txtarray;
		    var i;
		    var j;
		    var cmptype;
            window.open("../../helps/HelpForm.aspx?HelpNo="+helpno+"&IdField="+txtIDFld+"&TextField="+txtFld+"&TextAlso=T","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
	    }
	function Stock()
	    {
            window.open("../../Inventory/OpeningStockEntry.aspx?");
	    }
	function back()
		{ 
			window.close(); 
		} 
	function CheckLen()
		{
			var QualLen;
			Quarlen = document.Form1.Qual1.value;
			if (Quarlen.length > '200')
			{
				alert("Type Maximum 200 Words Words in Qualification!");
				document.Form1.Qual1.focus(); 
			}
		}

function checkOneField(jObj,jObjName,jErrMsg)
	{
		if(IsBlank(jObj.value))
				{
					if(IsBlank(jErrMsg)) jObj.focus(); 
					jErrMsg = jErrMsg + (IsBlank(jErrMsg) ? "" : ", " ) + jObjName;
				} 
		return jErrMsg
	}
function MakeUser()
	{
		//Make User Functioon Call from MOL Later by NT
	}	
function SameForm()
	{ 
		var strErrMsg = '';
		strErrMsg = checkOneField(document.Form1.EmpName,"Employee Name",strErrMsg);
		//strErrMsg = checkOneField(document.Form1.CardNo,"Card Number",strErrMsg);
		strErrMsg = checkOneField(document.Form1.Desg,"Designation",strErrMsg);
		strErrMsg = checkOneField(document.Form1.hdText[0],"Department",strErrMsg);
		strErrMsg = checkOneField(document.Form1.hdText[2],"Division",strErrMsg);
		strErrMsg = checkOneField(document.Form1.hdText[1],"Company",strErrMsg);
		strErrMsg = checkOneField(document.Form1.Dojoin,"Date of Joining",strErrMsg);

		if(!IsBlank(strErrMsg))
			{
				alert("The following information are mandatory & missing:\n" + strErrMsg + "\n\nCannot update");
				return false; 
			} 
		else	
			document.Form1.BtnUpdate.click();
	}
	//======================Family Details==================================================
    function OptRefClick(obj,RowIndex)
			{
				if(tblfamily.records<=1) 
					document.Form1.txtOptRef.value = obj.value;
				else
					document.Form1.txtOptRef[RowIndex-1].value = obj.value;
			}    
    function MyShowCalendar(txtFld,jIdx)
	    {
		    if (tblfamily.records < 1) return;
		    txtFld = txtFld + ( (tblfamily.records>1) ? '['+(jIdx-1)+']' : '');
			
		    ShowCalendar('D',txtFld,'../../Helps/');
	    }
	
	function Addfamily()
		{
			tblfamily.addItem('||||||','',1, <%=intDtFormat%>);
			if(tblfamily.records == 1)
				{
					document.Form1.txtrelation.focus();
				}
			else
				{
					document.Form1.txtrelation[tblfamily.records-1] .focus();
				}				
		}

	function Loadfamily()
		{
			<%
			    Dim strValue as string
                Dim j as integer
                Dim strRowText, strRowID as String
			
				response.write("tblfamily.heading = '&nbsp;|Relation|Name|DoB|Sex|Nominee|Remove';")
				dim intfamily as integer
				intfamily=0
				
				
				 '' -- Put Row Details ----------------------------
				    for j=0 to dtFamilyDtl.Rows.count-1
				        strRowText = "'" & "|" & Trim(dtFamilyDtl.rows(j).item("Relation")) _
				            & "|" & Trim(dtFamilyDtl.rows(j).item("Name")) _
				            & "|" & CommonFxn.DateCheck.DateToString(dtFamilyDtl.Rows(j).Item("DoB"), intDtFormat) _
				            & "|" & Val(dtFamilyDtl.rows(j).item("Sex")) _
				            & "|" & Val(dtFamilyDtl.rows(j).item("nominee")) & "|" & dtFamilyDtl.rows(j).item("RemoveFlag") & "'"
						Response.Write("tblfamily.addItem(" & strRowText & ", '" & Trim(dtFamilyDtl.rows(j).item("pRowID")) & "', " & intMode & ", "& intDtFormat &");" & vbnewline)
				    next
    	            '' ----------------------------------------------
			%>
		}

    function Savefamily()
		{
				var f=document.Form1;
				var i;
				var strfamily='';
				var objopt, jmalefemale=1;
				var jmale = 0, jfemale = 0;
				var objmale, objfemale;
				var intCount; 
				if(document.Form1.txtrelation.length==null)
				 {	
				        strfamily = f.txtrelation.value + '|' + f.txtname.value + 
					        '|' + f.txtDob.value + 
					        '|' + f.txtOptRef.value + 
					        '|' + ((f.chkNominee.checked) ? 1 : 0) +
					        '|' + f.hdRpRowID.value +
					        '|' + ((f.ChkCriteriaRem.checked) ? 1 : 0);
					        //alert(strfamily);
				  }
				else
					{
					    for(i=1;i<=tblfamily.records;i++)
					    { 
							    strfamily = strfamily + ((strfamily=='') ? "" : "~") + 
								    f.txtrelation[i-1].value + '|' + f.txtname[i-1].value +
								    '|' + f.txtDob[i-1].value +
								    '|' + f.txtOptRef[i-1].value + 
								    '|' + ((f.chkNominee[i-1].checked) ? 1 : 0) +
								    '|' + f.hdRpRowID[i-1].value +
								    '|' + ((f.ChkCriteriaRem[i-1].checked) ? 1 : 0);
				    	    }
				     }
		       f.hdfamily.value= strfamily;
		}
	//========================================================================
	
function pload()
	{
		if(<%=intAction%>==1 && window.opener != null)
			{
			if(window.opener.parent != null && window.opener.parent.EmployeeNav != null && window.opener.parent.EmployeeNav.document.Form1 != null && window.opener.parent.EmployeeNav.document.Form1.btnSearchGo != null)
					{
						window.opener.parent.EmployeeNav.document.Form1.btnSearchGo.click();
					}					
				else 
					{
						if(window.opener.document.Form1 != null && window.opener.document.Form1.btnSearchGo != null)
							{
								window.opener.document.Form1.btnSearchGo.click();
							}
					}
			}
		EnableDisableControls();
		CheckBoxesClick();
		callApplicable();
		CalculateEarnings();
		CalculateTotalLeave();
	}
</script>
    </div>
		<form id="Form1" method="post" enctype="multipart/form-data" runat="server">
				<table style="width:100%" cellspacing="0" cellpadding="1" border="0">
				<tr class='GroupHead' style="height:26">
				    <td nowrap align="left" colspan="5"><a id="Top" class='GroupHead'>&nbsp;
				        <%=iif(Trim(Employeetable.rows(0).item("EmpName"))<>"",Replace(Employeetable.rows(0).item("EmpName"),"'","&#39;"),"Employee") %>&nbsp;Details(s)</a>
				    </td>
				    <td noWrap align="right">
					    <input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
				    </td>
			    </tr>
				<tr>
					<td nowrap align="left" colspan="4"><asp:label id="lblErrorMsg" ForeColor="Red" Font-Size="X-Small" Font-Bold="True" Runat="server"></asp:label></td>
					<td noWrap align="right" colspan="2">&nbsp;
					<% if intmode <> 0 Then%>
						<input type="submit" name="BtnUpdate" id="BtnUpdate" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72' value="Update"/>
						<input type="button" id="BtnStockEntry" name="BtnStockEntry" value="Stock" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Stock()"/>
					<%End If%>
					</td>
				</tr>
				<tr>
					<td noWrap class="BorderLeft BorderTop BorderRight BorderBottom">Name</td>
					<td nowrap class="BorderTop BorderRight BorderBottom">
						<input type='text' class="InputNoBorder" id="EmpName" name="EmpName" maxlength='255' value='<%=Replace(Employeetable.rows(0).item("EmpName"),"'","&#39;")%>'/>
					</td>
					<td noWrap class="BorderTop BorderRight BorderBottom" >ID Card</td>
					<td class="BorderTop BorderRight BorderBottom">
					    <input type='text' class="InputNoBorder" id="CardNo" name="CardNo" value='<%=Replace(Employeetable.rows(0).item("CardNo"),"'","&#39;")%>' maxlength='50'/>
					</td>
					<td nowrap class="BorderTop BorderRight BorderBottom"  rowspan='5' valign='top' colspan='2'>
				    <table cellspacing="0" cellpadding="0" border="0">
						<tr>
							<td nowrap style="background-color:white"  align="center">
							    <%If EmployeeTable.Rows(0).Item("ImgName") <> "" Then
							            Dim strValue1 As String
							            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "UserProfile\" & Trim(EmployeeTable.Rows(0).Item("ImgName"))
							            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
							             "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue1, "/", "!~|") & _
							             "&Width=80&Height=30"
							            Response.Write("<img border='0' alt='' name='sketch' src='" & strValue1 & "'>")
	                            %>
							    <%else%>
								    <img src="../../sysImages/blank.gif" alt ="" style="BORDER-RIGHT: black thin solid; BORDER-TOP: black thin solid; BORDER-LEFT: black thin solid; WIDTH: 100px; BORDER-BOTTOM: black thin solid; HEIGHT: 100px" />
							    <%end if%>
							</td>
						</tr>
						<%if intmode <> 0 then%>
						<tr>
							<td colspan='2' class="BorderRight"  align='center'>
							<input id="EmpImg" type="file" runat="server" name="EmpImg" style="WIDTH: 70px; BORDER-TOP-STYLE: none; font-FAMILY: Arial, Verdana; BORDER-RIGHT-STYLE: none; BORDER-LEFT-STYLE: none; BORDER-BOTTOM-STYLE: none" title="Choose Image file" /></td>
						</tr>
						<%End if%>
					</table>
				</td> 
				</tr>
				<tr>
					<td noWrap class="BorderLeft BorderRight BorderBottom">Category</td>
					 <td class='BorderRight BorderBottom'>
					    <asp:DropDownList id="cboCategory" runat="server" onchange="CalculateEarnings()" Height="22" Width="150px" TabIndex="7" valign="Top"></asp:DropDownList>
				     </td>
					<td noWrap class="BorderRight BorderBottom">Sex</td>
					<%if intmode <> 0 then %>
					<td noWrap class="BorderRight BorderBottom" align ='left'>
					    <asp:dropdownlist id="CboSex" runat="server" Height="22" Width="140px"></asp:dropdownlist>
					</td>	
					<%else%>
						<td class="BorderRight BorderBottom"><%=iif(val(Employeetable.rows(0).item("sex"))=0,"Male","Female")%>
						</td>
					<%End if%>	
			    </tr>
				<tr>
				    <td nowrap class="BorderRight BorderBottom">
				        <%="<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "405" & Chr(34) & ")'>Department</a>" & "&nbsp;"%>
				    </td>
					<%	
					    Response.Write("<td class='BorderRight BorderBottom'>")
					    Response.Write("<input name='hdDepartment' class='InputNoBorder' id ='hdDepartment' type='text' value ='" & EmployeeTable.Rows(0).Item("DeptName") & "' >")
					    Response.Write("<input name='hdDepartmentID' class='InputNoBorder' id ='hdDepartmentID' type='hidden'; value ='" & EmployeeTable.Rows(0).Item("DeptID") & "' >")
					    If intMode <> 0 Then
					        Response.Write("<IMG name='imgHelp2' style='CURSOR: pointer' alt='' src='images/file.gif' onclick='OpenForm(782, " & Chr(34) & "hdDepartment" & Chr(34) & "," & Chr(34) & "hdDepartmentID" & Chr(34) & ")'>")
					    End If
					    Response.Write("</td>")
					%>
				        <td nowrap class="BorderRight BorderBottom">
				            <%="<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "410" & Chr(34) & ")'>Designation</a>" & "&nbsp;"%>
				        </td>
					<%					    
					    Response.Write("<td class='BorderRight BorderBottom'>")
					    Response.Write("<input name='hdDesignation' class='InputNoBorder' id='hdDesignation' readonly type='text' value ='" & EmployeeTable.Rows(0).Item("DesgName") & "' >")
					    Response.Write("<input name='hdDesignationID' class='InputNoBorder' id ='hdDesignationID' type='hidden'; value ='" & EmployeeTable.Rows(0).Item("DesgID") & "'>")
					    If intMode <> 0 Then
					        Response.Write("<IMG name='imgHelp3' style='CURSOR: pointer' alt='' src='images/file.gif' onclick='OpenForm(783, " & Chr(34) & "hdDesignation" & Chr(34) & "," & Chr(34) & "hdDesignationID" & Chr(34) & ")'>")
					    End If
					    Response.Write("</td>")
					%>
				</tr>
				<tr>
				    <td noWrap class="BorderLeft BorderRight BorderBottom">PF/ESI</td>
				    <td noWrap class="BorderRight BorderBottom" align ='left'>
				        <asp:dropdownlist id="cboPF" runat="server" Height="22" Width="150px" onchange="EnableDisableControls()"></asp:dropdownlist>
					</td>
					<td noWrap class="BorderRight BorderBottom" colspan='2'>
						<asp:dropdownlist id="cboEmp" runat="server" Height="22" Width="300px"></asp:dropdownlist>
					    <input type="checkbox" id="chkEsiApplicable" name="chkEsiApplicable" value='<%=Replace(Employeetable.rows(0).item("tinESIApplicable"),"'","&#39;")%>' onclick='CheckBoxesClick()' />
					    ESI Applicable
					</td>
				</tr>
				<tr>
				    <td noWrap class="BorderLeft BorderRight BorderBottom">Dates</td>
				    <td noWrap class="BorderBottom BorderRight questions" colspan='3'>Joining
					<%					    					    
					    Response.Write("<input type='text' class='InputNoBorder' id='Dojoin' name='Dojoin' value='" & CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("Dojoin"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' maxlength='10'>")
					    If intMode <> 0 Then
					        Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','Dojoin','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' TabIndex='95' />")
					    End If
					%>&nbsp;Leaving&nbsp;
					<%					    
					    Response.Write("<input type='text' class='InputNoBorder' id='DoLvng' name='DoLvng' value='" & CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoLvng"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' maxlength='10'>")
					    If intMode <> 0 Then
					        Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','DoLvng','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' TabIndex='95' />")
					    End If
					%>&nbsp;Conf&nbsp;
					<%
					    Response.Write("<input type='text' class='InputNoBorder' id='DoConf' name='DoConf' value='" & CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoConf"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' maxlength='10'>")
					    If intMode <> 0 Then
					        Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','DoConf','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' TabIndex='95' />")
					    End If
					%>
				</td>
				</tr>
                <tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
				<tr>
			        <td colspan="6" align="left" class='silver BorderLeftSilver BorderTopSilver BorderBottomWhite'>
                        <a id='A3' name='Items' class='questions Bold SmallCaps'>&nbsp;Details</a></td>
				</tr>
				<tr>
				    <td nowrap class="BorderRight BorderBottom">
		                    <%="<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "430" & Chr(34) & ")'>Shift</a>" & "&nbsp;"%>
		            </td>
					<%	
					    Response.Write("<td class='BorderRight BorderBottom'>")
					    Response.Write("<input name='hdShift' class='InputNoBorder' id='hdShift' readonly type='text' value ='" & EmployeeTable.Rows(0).Item("ShiftName") & "' >")
					    Response.Write("<input name='hdShiftID' class='InputNoBorder' id='hdShiftID' type='hidden'; value ='" & EmployeeTable.Rows(0).Item("ShiftID") & "' >")
					    If intMode <> 0 Then
					        Response.Write("<IMG name='imgHelp' style='CURSOR: pointer' alt='' src='images/file.gif' onclick='OpenForm(785, " & Chr(34) & "hdShift" & Chr(34) & "," & Chr(34) & "hdShiftID" & Chr(34) & ")'>")
					    End If
					    Response.Write("</td>")
					%>
					<td noWrap class="BorderRight BorderBottom">Pay Mode</td>
					<td noWrap class="BorderRight BorderBottom"  align ='left'>
						<select id="cboPayMode" name="cboPayMode" style="height:22px; width:140px">
							<option value='0' <%= iif(val(Employeetable.rows(0).item("tinPayMode"))=0 ,"Selected","") %>>Bank</option>
							<option value='1' <%= iif(val(Employeetable.rows(0).item("tinPayMode"))=1 ,"Selected","") %>>Cash</option>
							<option value='2' <%= iif(val(Employeetable.rows(0).item("tinPayMode"))=2 ,"Selected","") %>>Cheque</option>
						</select>
					</td>
					<td nowrap class="BorderRight BorderBottom"  rowspan='2' colspan='2'>
				    <table cellspacing="0" cellpadding="0" border="0">
						<tr>
					            <td noWrap>Income</td>
					            <td noWrap>
					                <input type="checkbox" id="chkTaxable" name="chkTaxable" value='' onclick='' />Taxable
					            </td>
			            </tr>
			            <tr>
			                <td noWrap>OT</td>
				            <td noWrap>
				                <input type="checkbox" id="chkApplicable" name="chkApplicable" value='' onclick='callApplicable()' />Applicable
				            </td>
			            </tr>
			            <%--<tr>
			                <td colspan="2" class="BorderTop">
			                    <input type="text" class='InputNoBorder' id="txtApplicable" name="txtApplicable" value='' onclick='' />
			                </td>
			            </tr>--%>
					</table>
				</td>
				</tr>
				<tr>
				    <td noWrap class="BorderLeft BorderRight BorderBottom">PA No.</td>
					<td class="BorderRight BorderBottom">
					    <input type='text' class='InputNoBorder' id="txtPaNo" name="txtPaNo" value='<%=Replace(Employeetable.rows(0).item("PANo"),"'","&#39;")%>' maxlength='50'/>
					</td>
					<td noWrap class="BorderRight BorderBottom">Ins. Policy</td>
					<td class="BorderRight BorderBottom">
					    <input type='text' class='InputNoBorder' id="txtPolicy" name="txtPolicy" value='<%=Replace(Employeetable.rows(0).item("InsPolicy"),"'","&#39;")%>' maxlength='50'/>
					</td>
				</tr>
				<tr>
				    <td noWrap class="BorderLeft BorderRight BorderBottom">Bank A/C</td>
					<td class="BorderRight BorderBottom">
					    <input type='text' class='InputNoBorder' id="txtBAccount" name="txtBAccount" value='<%=Replace(Employeetable.rows(0).item("BAccount"),"'","&#39;")%>' maxlength='50'/>
					</td>
					<td noWrap class="BorderRight BorderBottom">Work Catg</td>
				    <td noWrap class="BorderRight BorderBottom"  align ='left'>
				        <select id="cboWorkCatg" name="cboWorkCatg" style="height:22px; width:140px">
							    <option value='0' <%= iif(val(Employeetable.rows(0).item("tinWorkCatg"))=0 ,"Selected","") %>>Supervisor/Manager</option>
							    <option value='1' <%= iif(val(Employeetable.rows(0).item("tinWorkCatg"))=1 ,"Selected","") %>>Worker</option>
							    <option value='2' <%= iif(val(Employeetable.rows(0).item("tinWorkCatg"))=2 ,"Selected","") %>>Other</option>
					    </select>
					</td>
					<td noWrap class="BorderBottom" colspan="2">
			            <input type="text" class='InputNoBorder' id="txtApplicable" name="txtApplicable" style="text-align:right" value='<%=Replace(Employeetable.rows(0).item("OtApplicableValue"),"'","&#39;")%>' onblur='checkInteger(this,0)' />
			        </td>
				</tr>
				<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
				<tr>
			        <td colspan="6" align="left" class='silver BorderLeftSilver BorderTopSilver BorderBottomWhite'>
                        <a id='A1' class='questions Bold SmallCaps'>&nbsp;Leaves</a></td>
				</tr>
				 <tr>
				        <td class="BorderLeft BorderRight BorderBottom">
				            <%="<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "435" & Chr(34) & ")'>Leaves</a>" & "&nbsp;"%>
				        </td>
                        <td class='BorderRight BorderBottom' colspan="5">
					        <asp:DropDownList id="cboLeave" runat="server" Height="22" Width="150px" TabIndex="7" onchange="CalculateTotalLeave()"></asp:DropDownList>
				        </td>
				 </tr>
				 <tr>				    
				    <td align="left" colspan="6" class="silver Bold XXSmall BorderLeftWhite">
				        <table cellpadding='1' border="0">
			                <tr>
					            <td align="center" class="questions Bold XXSmall ">Leave</td>
					            <td align="center" class="questions Bold XXSmall ">C/F</td>
					            <td align="center" class="questions Bold XXSmall ">YTD</td>
				            </tr>
				            <%
				                Dim intTotalLeave As Integer
				                Dim strLeavepRowID As String
				                Dim strCF As String
				                Dim strYTD As String
				                strLeavepRowID = ""
				                strCF = ""
				                strYTD = ""
				                For intTotalLeave = 0 To 4
				                    If intTotalLeave < dtLeave.Rows.Count Then
				                        strLeavepRowID = dtLeave.Rows(intTotalLeave).Item("pRowID")
				                        strCF = dtLeave.Rows(intTotalLeave).Item("CF")
				                        strYTD = dtLeave.Rows(intTotalLeave).Item("YTD")
				                    Else
				                        strLeavepRowID = ""
				                        strCF = ""
				                        strYTD = ""
				                    End If
				                    Response.Write("<tr>")
				                    Response.Write("<td align=center class='silver'>")
				                    Response.Write("<input name='txtLeave' id='txtLeave' class='InputNoBorder' type='text' readonly>")
				                    Response.Write("<input name='hdLeavepRowID' id='hdLeavepRowID' type='hidden' value='" & strLeavepRowID & "' >")
				                    Response.Write("</td>")
				                    Response.Write("<td align=center class='silver'>")
				                    Response.Write("<input name='hdCF' id='hdCF' style='text-align:right' class='InputNoBorder' type='text' value='" & strCF & "' onblur='checkInteger(this,0)'>")
				                    Response.Write("</td>")
				                    Response.Write("<td align=center class='silver'>")
				                    Response.Write("<input name='hdYTD' id='hdYTD' style='text-align:right' class='InputNoBorder' type='text' value ='" & strYTD & "' onblur='checkInteger(this,0)'>")
				                    Response.Write("</td>")
				                    Response.Write("<td align=center class='silver'></td>")
				                    Response.Write("<td align=center class='silver'></td>")
				                    Response.Write("</tr>")
				                Next
				            %>
				        </table>
				    </td>
				</tr>
				<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
				<tr>
			        <td colspan="6" align="left" class='silver BorderLeftSilver BorderTopSilver BorderBottomWhite'>
                        <a id='A2' class='questions Bold SmallCaps'>&nbsp;Salary Package</a></td>
				</tr>
				<tr>
                    <td align="center" class="questions Bold XXSmall silver ">Earning</td>
                    <td align="center" class="questions Bold XXSmall silver">Amounts</td>	                            
                    <td align="center" class="questions Bold XXSmall silver">Deductions</td>
                    <td align="center" class="questions Bold XXSmall silver">Amounts</td>
                    <td align="center" class="questions Bold XXSmall silver">&nbsp;</td>
                    <td align="center" class="questions Bold XXSmall silver">&nbsp;</td>
                </tr>
                <tr>
                    <%
                        Dim intTotalSal As Integer
                        Dim strEAmmount As String
                        Dim strDAmmount As String
                        Dim strFld_Name As String
                        Dim strESalPosition As String
                        Dim strDSalPosition As String
                        Dim strEpRowID As String
                        Dim strDpRowID As String
                        Dim str As String
                        Dim strRF As String
                        Dim ar() As String
                        Dim i, j As Integer
                        
                        
                        i = 0 : j = 0 : str = ""
                        
                        For intTotalSal = 0 To 9
                            strEpRowID = ""
                            strESalPosition = ""
                            strEAmmount = ""
                            
                            If i < dtESalary.Rows.Count Then
                                str = dtESalary.Rows(i).Item("Fld_Name")
                                strRF = Left(str, 1)
                                ar = str.Split(strRF)
                                If strRF = "E" Then
                                    If (intTotalSal + 1) = ar(1) Then
                                        strEpRowID = dtESalary.Rows(i).Item("pRowID")
                                        strESalPosition = dtESalary.Rows(i).Item("SalPosition")
                                        strEAmmount = dtESalary.Rows(i).Item("Ammount")
                                        i = i + 1
                                    Else
                                        
                                    End If
                                End If
                            End If
                            
                            strDpRowID = ""
                            strDSalPosition = ""
                            strDAmmount = ""
                            
                            If j < dtDSalary.Rows.Count Then
                                str = dtDSalary.Rows(j).Item("Fld_Name")
                                strRF = Left(str, 1)
                                ar = str.Split(strRF)
                                If strRF = "D" Then
                                    If (intTotalSal + 1) = ar(1) Then
                                        strDpRowID = dtDSalary.Rows(j).Item("pRowID")
                                        strDSalPosition = dtDSalary.Rows(j).Item("SalPosition")
                                        strDAmmount = dtDSalary.Rows(j).Item("Ammount")
                                        j = j + 1
                                    Else
                                        
                                    End If
                               End If
                            End If
                
                            Response.Write("<tr>")
                            Response.Write("<td align=center class='silver'>")
                            Response.Write("<input id='txtEarnings' name='txtEarnings' class='InputNoBorder' type='text' readonly>")
                            Response.Write("<input name='hdEarnings' id='hdEarnings' class='InputNoBorder' type='hidden' >")
                            Response.Write("<input name='hdESalPosition' id='hdESalPosition' class='InputNoBorder' type='hidden' value='' >")
                            Response.Write("<input name='hdEFld_Name' id='hdEFld_Name' class='InputNoBorder' type='hidden' >")
                            Response.Write("<input name='hdEpRowID' id='hdEpRowID' type='hidden' value='" & strEpRowID & "' >")
                            Response.Write("</td>")
                            Response.Write("<td align=center class='silver'>")
                            Response.Write("<input id='txtErAmmount' name='txtErAmount' style='text-align:right' class='InputNoBorder' type='text' value='" & strEAmmount & "'  onblur='checkInteger(this,0)'>")
                            Response.Write("</td>")
                            Response.Write("<td align=center class='silver'>")
                            Response.Write("<input id='txtDeductions' name='txtDeductions' class='InputNoBorder' type='text' readonly>")
                            Response.Write("<input name='hdDeductions' id='hdDeductions' class='InputNoBorder' type='hidden' >")
                            Response.Write("<input name='hdDSalPosition' id='hdDSalPosition' class='InputNoBorder' type='hidden' value='' >")
                            Response.Write("<input name='hdDFld_Name' id='hdDFld_Name' class='InputNoBorder' type='hidden' >")
                            Response.Write("<input name='hdDpRowID' id='hdDpRowID' type='hidden' value='" & strDpRowID & "' >")
                            Response.Write("</td>")
                            Response.Write("<td align=center class='silver'>")
                            Response.Write("<input id='txtDeAmmount' name='txtDeAmmount' style='text-align:right' class='InputNoBorder' type='text' value='" & strDAmmount & "'  onblur='checkInteger(this,0)'>")
                            Response.Write("</td>")
                            Response.Write("<td align=center class='silver'></td>")
                            Response.Write("<td align=center class='silver'></td>")
                            Response.Write("</tr>")
                        Next
                    %>
                </tr>
                
				<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
				<tr>
			        <td colspan="6" align="left" class='silver BorderLeftSilver BorderTopSilver BorderBottomWhite'>
                        <a id='A4' class='questions Bold SmallCaps'>&nbsp;Personal Information</a></td>
				</tr>
				
				<tr>
				    <td noWrap class="BorderLeft BorderRight BorderBottom" >F/H Name</td>
					<td class="BorderRight BorderBottom">
					    <input type='text'  class='InputNoBorder' id="txtFHName" name="txtFHName" value='<%=Replace(Employeetable.rows(0).item("FhName"),"'","&#39;")%>' maxlength='50'/>
					</td>
					<td noWrap class="BorderRight BorderBottom">Date Of Birth</td>
					<td noWrap class="BorderRight BorderBottom" align ='left'>
						<%					    
						    Response.Write("<input type='text' class='InputNoBorder' id='DoBirth' name='DoBirth' value='" & CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DOBirth"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' maxlength='10'>")
						    If intMode <> 0 Then
						        Response.Write("&nbsp;&nbsp;<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','DoBirth','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' TabIndex='95' />")
						    End If
						    
				        %>
					</td>	
					<td align="left" rowspan="5" colspan="2">
					    <table style="WIDTH: 100%;" cellpadding='0' border="0">
			                <tr>
					            <td noWrap colspan="2" class="BorderBottom">Qualification</td>
				            </tr>
				            <tr>
				                <td noWrap rowspan="4" colspan="2">
				                    <%Response.Write("<TEXTAREA id='Qual1' name='Qual1' rows='6' cols='80' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%'  onblur='javascript:CheckTextAreaLength(this,200)' TabIndex='19'>" & EmployeeTable.Rows(0).Item("Qual1") & "</TEXTAREA>")%>
					            </td>
				            </tr>
				        </table>
					</td>		
				</tr>
				<tr>
				    <td noWrap class="BorderLeft BorderRight BorderBottom">City</td>
					<td class="BorderRight BorderBottom" >
					    <input type='text'  class='InputNoBorder' name="City" id="City" value='<%=Replace(Employeetable.rows(0).item("City"),"'","&#39;")%>' maxlength='60' />
					</td>
					<td noWrap colspan="2" valign="middle" class="BorderRight BorderBottom">Address</td>
				</tr>
				
				<tr>
				    <td noWrap class="BorderLeft BorderRight">Zip</td>
					<td class="BorderRight questions" >
					    <input type='text' class='InputNoBorder' id="Zip" name="Zip" value='<%=Replace(Employeetable.rows(0).item("Zip"),"'","&#39;")%>' maxlength='60' />
					</td> 
					<td colspan="2" valign="top" class="BorderRight" >
					    <%Response.Write("<TEXTAREA id='Add2' name='Add2' rows='5' cols='80' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,200)' TabIndex='19'>" & Replace(EmployeeTable.Rows(0).Item("add2"), "'", "&#39;") & "</TEXTAREA>")%>
					</td>
				</tr>
				<tr>
					<td class="BorderLeft BorderTop BorderRight"  valign ='top'>Phones</td>
					<td colspan='3' class="BorderRight BorderTop"  valign ='top'>Personal
					    <input type='text'  class='InputNoBorder' style="width:140px" name="PhoneNo1" id="PhoneNo1" value='<%=Replace(Employeetable.rows(0).item("PhoneNo1"),"'","&#39;")%>' maxlength='50' />&nbsp;&nbsp;&nbsp;&nbsp;Mobile
					    <input type='text'  class='InputNoBorder' style="width:140px" name="PhoneNo2" id="PhoneNo2" value='<%=Replace(Employeetable.rows(0).item("PhoneNo2"),"'","&#39;")%>' maxlength='50' />&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Office
					    <input type='text'  class='InputNoBorder' style="width:140px" name="PhoneNo3" id="PhoneNo3" value='<%=Replace(Employeetable.rows(0).item("PhoneNo3"),"'","&#39;")%>' maxlength='50' />
				    </td>
				</tr>
				
				<tr>
				    <td colspan='6' class="BorderLeft BorderRight BorderTop"  valign ='top'>Entitlement/Perks</td>
				</tr>
				<tr>
	                <td align="center" class="silver Bold XXSmall">Perks</td>
	                <td align="center" class="silver Bold XXSmall">Amounts</td>
	                <td align="center"  class="silver Bold XXSmall">Calculation</td>
	                <td align="center" class="silver Bold XXSmall">Period</td>
	                <td align="center" class='silver Bold XXSmall'></td>)
                    <td align="center" class='silver Bold XXSmall'></td>)
	            </tr>
	             <%
	                 Dim intCount As Integer
	                 Dim strCalculateId As String
	                 Dim strPeriodId As String
	                 For intCount = 0 To dtEntitle.Rows.Count - 1
	                     Response.Write("<tr>")
	                     Response.Write("<td align=center class='silver'>" & dtEntitle.Rows(intCount).Item("MainDescr") & "</td>")
	                     Response.Write("<td align=center class='silver'>")
	                     If dtPerks.Rows.Count > 0 Then
	                         Response.Write("<input name='hdAmmount' class='InputNoBorder' id='hdAmmount' style='text-align:right' type='text' value ='" & dtPerks.Rows(intCount).Item("Ammount") & "' onblur='checkInteger(this,0)'>")
	                         Response.Write("<input name='hdPerkID' class='InputNoBorder' id='hdPerkID' type='hidden'; value ='" & dtEntitle.Rows(intCount).Item("pGenRowID") & "' >")
	                         Response.Write("<input name='hdEmpHdrID' class='InputNoBorder' id='hdEmpHdrID' type='hidden'; value ='" & dtPerks.Rows(intCount).Item("EmpHdrID") & "' >")
	                         Response.Write("</td>")
	                         Response.Write("<td align=center class='silver'>")
	                         strCalculateId = ""
	                         If Trim(dtPerks.Rows(intCount).Item("Calculate")) <> "" Then strCalculateId = Trim(dtPerks.Rows(intCount).Item("Calculate"))
	                         Response.Write("<select id='cboCalculate' name='cboCalculate'>")
	                         Response.Write("<option '" & IIf(Val(dtPerks.Rows(intCount).Item("Calculate")) = 0, " selected ", "") & "' value=0>Actual</option>")
	                         Response.Write("<option '" & IIf(Val(dtPerks.Rows(intCount).Item("Calculate")) = 1, " selected ", "") & "' value=1>Fixed</option>")
	                         Response.Write("<option '" & IIf(Val(dtPerks.Rows(intCount).Item("Calculate")) = 2, " selected ", "") & "' value=2>Variable</option>")
	                         Response.Write("<input type='hidden' id='hdCalculateId' name='hdCalculateId' value='" & strCalculateId & "' />")
	                         Response.Write("</td>")
	                         Response.Write("<td align=center class='silver'>")
	                         Response.Write("<select id='cboPeriod' name='cboPeriod'>")
	                         Response.Write("<option '" & IIf(Val(dtPerks.Rows(intCount).Item("Period")) = 0, " selected ", "") & "' value=0>Monthly</option>")
	                         Response.Write("<option '" & IIf(Val(dtPerks.Rows(intCount).Item("Period")) = 1, " selected ", "") & "' value=1>Annually</option>")
	                         Response.Write("</td>")
	                         Response.Write("<td align=center class='silver'></td>")
	                         Response.Write("<td align=center class='silver'></td>")
	                         Response.Write("</tr>")
	                     Else
	                         Response.Write("<input name='hdAmmount' class='InputNoBorder' id='hdAmmount' style='text-align:right' type='text' value ='' >")
	                     
	                         Response.Write("<input name='hdPerkID' class='InputNoBorder' id='hdPerkID' type='hidden'; value ='" & dtEntitle.Rows(intCount).Item("pGenRowID") & "' >")
	                         Response.Write("<input name='hdEmpHdrID' class='InputNoBorder' id='hdEmpHdrID' type='hidden'; value ='' >")
	                         Response.Write("</td>")
	                         Response.Write("<td align=center class='silver'>")
	                         strCalculateId = ""
	                         'If Trim(dtPerks.Rows(intCount).Item("Calculate")) <> "" Then strCalculateId = Trim(dtPerks.Rows(intCount).Item("Calculate"))
	                         Response.Write("<select id='cboCalculate' name='cboCalculate'>")
	                         Response.Write("<option value=0>Actual</option>")
	                         Response.Write("<option value=1>Fixed</option>")
	                         Response.Write("<option value=2>Variable</option>")
	                         Response.Write("<input type='hidden' class='InputNoBorder' id='hdCalculateId' name='hdCalculateId' value='" & strCalculateId & "' />")
	                         Response.Write("</td>")
	                         Response.Write("<td align=center class='silver>")
	                         Response.Write("<select id='cboPeriod' name='cboPeriod'>")
	                         Response.Write("<option value=0>Monthly</option>")
	                         Response.Write("<option value=1>Annually</option>")
	                         Response.Write("</td>")
	                         'Response.Write("<td align=center class='silver'></td>")
	                         'Response.Write("<td align=center class='silver'></td>")
	                         Response.Write("</tr>")
	                     End If
	                 Next
			     %>
			  <tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
			</table>
			<table width="100%" cellpadding='1' border="0">
			    <tr>
			        <td colspan="6" align="left" class='silver BorderLeftSilver BorderTopSilver BorderBottomWhite'>
                        <a id='A5' class='questions Bold SmallCaps'>&nbsp;PF/ESI Details</a></td>
				</tr>
				<tr>
				    <td noWrap class="BorderLeft BorderRight BorderBottom">No.</td>
					<td colspan="3" class="BorderRight BorderBottom">
					    <input type='text' class='InputNoBorder' style="text-align:right" id="txtNo" name="txtNo" value='<%=Replace(Employeetable.rows(0).item("PfEsiNo"),"'","&#39;")%>' maxlength='50'/>
					</td>
					<td noWrap class="BorderRight BorderBottom">VPF%</td>
					<td class="BorderRight BorderBottom">
					    <input type='text'  class='InputNoBorder' style="text-align:right" id="txtVPF" name="txtVPF" value='<%=Employeetable.rows(0).item("percentVPF")%>' maxlength='50' onblur='checkInteger(this,0)'/>
					</td>
				</tr>
				<tr>
				    <td noWrap class="BorderLeft BorderRight BorderBottom"  colspan="4">Date of Membership</td>
				    <td noWrap class="BorderRight BorderBottom"  colspan="2">ESI Details of Employee</td>
				</tr>
				<tr>
					<td noWrap class="BorderLeft BorderRight BorderBottom">PF
					    <%	
					        Response.Write("<td class='BorderRight BorderBottom'>")
					        Response.Write("<input type='text' class='InputNoBorder' name='DoPF' id='DoPF' value='" & CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoPF"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' maxlength='10'>")
					        if intMode <> 0 Then
					            Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','DoPF','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelpPF' id='imgHelpPF' TabIndex='95' />")
					        End If
					        Response.Write("</td>")
					    %>
				    </td>
				    <td noWrap class="BorderRight BorderBottom">EPS
					    <%					
					        Response.Write("<td class='BorderRight BorderBottom'>")
					        Response.Write("<input type='text' class='InputNoBorder' id='DoEPS' name='DoEPS' value='" & CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoEPS"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' maxlength='10'>")
					        If intMode <> 0 Then
					            Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','DoEPS','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelpEPS' TabIndex='95' />")
					        End If
					        Response.Write("</td>")
					    %>
				    </td>
					<td noWrap class='BorderRight BorderBottom'>ESI No.</td>
					<td class='BorderRight BorderBottom'>
					    <input type='text' class='InputNoBorder' id="txtEsiNo" style="text-align:right" name="txtEsiNo" value='<%=Replace(Employeetable.rows(0).item("ESINo"),"'","&#39;")%>' maxlength='50'/>
				    </td>
				</tr>
				<tr>
					<td noWrap class="BorderLeft  BorderRight BorderBottom">1st
					<%
					    Response.Write("<td class='BorderRight BorderBottom'>")
					    Response.Write("<input type='text' class='InputNoBorder' id='DoFirst' name='DoFirst' value='" & CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoFirst"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' maxlength='10'>")
					    If intMode <> 0 Then
					        Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','DoFirst','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelpFirst' TabIndex='95' />")
					    End If
					    Response.Write("</td>")
					%>
					</td>
					<td noWrap class="BorderRight BorderBottom">FPS
					<%
					    Response.Write("<td class='BorderRight BorderBottom'>")
					    Response.Write("<input type='text' class='InputNoBorder' id='DoFPS' name='DoFPS' value='" & CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoFPS"), intDtFormat) & "' onblur='checkDate(this," & intDtFormat & ",0)' maxlength='10'>")
					    If intMode <> 0 Then
					        Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','DoFPS','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelpFPS' TabIndex='95' />")
					    End If
					    Response.Write("</td>")
					%>					
				</td>
		            <td nowrap class="BorderRight BorderBottom">
		                <%="<a class='AncHomePage' href='javascript:EditGenDef(" & Chr(34) & "415" & Chr(34) & ")'>Dispensary</a>" & "&nbsp;"%>
		            </td>
					    <%	
					        Response.Write("<td nowrap class='BorderRight BorderBottom'>")
					        Response.Write("<input name='hdDispensary' class='InputNoBorder' id='hdDispensary' readonly type='text' value ='" & EmployeeTable.Rows(0).Item("DispensaryName") & "' >")
					        Response.Write("<input name='hdDispensaryID' class='InputNoBorder' id='hdDispensaryID' type='hidden'; value ='" & EmployeeTable.Rows(0).Item("DispensaryID") & "' >")
					        If intMode <> 0 Then
					            Response.Write("<IMG name='imgHelpDispensary' id='imgHelpDispensary' style='CURSOR: pointer' alt='' src='images/file.gif' onclick='OpenForm(787, " & Chr(34) & "hdDispensary" & Chr(34) & "," & Chr(34) & "hdDispensaryID" & Chr(34) & ")'>")
					        End If
					        Response.Write("</td>")
					    %>
				</tr>
				<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>
                <tr class='silver' style ="height:22">
                    <td colspan='5' class='silver BorderLeftSilver BorderTopSilver BorderBottomWhite'>
                        <a id='Items' class='questions Bold SmallCaps'>&nbsp;Family Details</a></td>
                    <td nowrap align='right' class='silver BorderRightSilver BorderTopSilver BorderBottomWhite' valign='middle'>&nbsp;
                    <%if intmode <> 0 then%>
                        <input id='btnfamily' name='btnfamily' class='InputTopButton AncHomePage' type='button' value='Add' onclick='javascript:Addfamily()'/>
                    <%end if%>
                    </td>
                </tr>
			    <tr>
				    <td nowrap colspan='6' align ='center'>
					    <table class='MultiListfamily' name='tblfamily' id='tblfamily' onload="Loadfamily()" border='1' style="width:100%; font-family:Arial; border-color:#466542"  cellpadding='0' cellspacing='0'>
					    </table>
					    <input type="hidden" name="hdfamily" id="hdfamily" />
				    </td>
			</tr>
			</table>
			<input id="hdempID" type="hidden" name="hdEmpID" value="<%= strpRowID%>" />
			<input id="HdEmpImgID" type="hidden" name="HdEmpImgID" value="<%= strImgID%>" />
			<input type="hidden" name="hdpRowID" id="hdpRowID" value="<%=strpRowID%>" />
			<input type="hidden" id="hdsave" name="hdsave" value='' />
			<input type="hidden" id="hdErSal" name="hdErSal" value='' />
			<input type="hidden" id="hdDeSal" name="hdDeSal" value='' />
			<input type="hidden" id="hdLeave" name="hdLeave" value='' />
		</form>
	</body>
</html>
