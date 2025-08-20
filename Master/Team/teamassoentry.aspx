<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TeamAssoEntry" CodeFile="TeamAssoEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrteamassoentry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" topmargin="0" leftmargin="0" rightmargin="0" bottommargin="0">
    <div runat="server">
    <script language="javascript">
		
        <%
            FrontObject.JSComboArray(dtSubTeam, "SubTeam")
        %>
        
        function ShowTree1(objTbl, objImg)
            {
                if(objTbl == null) return;
                var jShow = ( (objTbl.style.display == 'none') ? 1 : 0);
                objTbl.style.display = ( (jShow==1) ? '' : 'none');
                objImg.src = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/"%>'
                    + ( (jShow==1) ? 'minus.gif' : 'plus.gif');
            }
    	function Save()
			{	
				var j, strPrd='', strCbo='';
				if (document.Form1.hdAssoProduct.length != null)
				    {
				        for(j=0;j<document.Form1.hdAssoProduct.length;j++) //SubTeam Cbo
                                {
                                   strPrd += document.Form1.hdAssoProduct[j].value + "|";
                                   strCbo += document.Form1.cboST[j].value + "|";
                                }
                    }
                 else
                    {
                        strCbo = document.Form1.cboST.value;
                    }
                                 
				document.Form1.hdReturnPrd.value = strPrd; 
				document.Form1.hdReturnCbo.value = strCbo; 
				document.Form1.hdChk.value = ((document.Form1.ChkAll.checked) ? 1 : 0);
				return true;
			}
//		
    // =================== End - Combo =======================================
  //------------------------------------------------------------------------------------  
        function CheckClick()
            {
                var l;
              
                if(document.Form1.cboST == null || document.Form1.hdSubTeamID.length == null) return;
                for(l=1;l<document.Form1.cboST.length;l++) //SubTeam Cbo
                       document.Form1.cboST[l].disabled = document.Form1.ChkAll.checked; 
                CboChange(null, 0);
            }    
            
        function CboChange(obj, xindex)
            {
                var l;
                if(document.Form1.cboST == null || document.Form1.hdSubTeamID.length == null) return;

                for(l=xindex;l<document.Form1.cboST.length;l++) {
                        if(obj != null && obj[l].value != obj[xindex].value) return;
                        document.Form1.cboST[l].value =  document.Form1.cboST[xindex].value;
		                document.Form1.hdSubTeamID[l].value = document.Form1.cboST[l].value;
                    }
            }  
		         
		function back()
			{
		    	window.close();
			}
			
        function EditGenDef(jGenID)
			{
				<%
					if CommonFxn.User.ContactType > 0 Then Response.Write("return;" & vbnewline)
				%>
				window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID=&pRowID=&GenTypeID=05&OptionID=301085000","_blank","toolbars=no, scrollbars, status=no, width=600, height=400");
				return;
			}
		
		function openTeam()
		    {
		        var jTeamType ;
		        
		        if (<%=strAssoType%> == '01')
		            jTeamType = '01'
		        else if (<%=strAssoType%> == '02')
		            jTeamType = '03'   
		         
		        window.open("TeamNav.aspx?OptionID=301081000&TeamType="+jTeamType+"","_blank","toolbar=no, status=yes, scrollbars, width=600, height=400");
		    }   	
		function pload()
			{
                FillComboArray(document.Form1.cboST, SubTeamArray, document.Form1.hdSubTeamID);
			    <%
			    If blnIsAllProduct And dtTeamProduct.Rows.Count < 1 Then 
			        Response.Write("document.Form1.ChkAll.checked = true;" & vbnewline)
			        Response.Write("CheckClick();" & vbnewline)
			    else if ds.Tables(2).Rows.Count = 1 And dtTeamProduct.Rows.Count > 1 Then   
			        Response.Write("document.Form1.ChkAll.checked = true;" & vbnewline)
			        Response.Write("CheckClick();" & vbnewline)
			    End If     
			    %>
			        
                 if(<%=intSaveSuccess%>==1 || <%=intDeleteSuccess%>==1){
                        if (GetParentObjectByID('btnUpdate') != null)
                            SetParentAttributeByID('btnUpdate', '', 'click', '');
                        CloseME();
                    }
				
                <%
	                If Not Page.IsPostBack Then
        	                Response.Write("   jsSetWindowPosition(780, screen.availHeight-40, true);" & vbNewLine)
	                End If
                %>

				if(document.Form1.txtDept != null) document.Form1.txtDept.focus();
			}
		</script>
    </div>
		<form id="Form1" method="post" encType="multipart/form-data" runat="server">
			<% dim strValue as String  %>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="6">
						<A name="Top"> <%=dtAsso.Rows(0).Item("MainDescr")%> Team Details</A>
					</td>
					<td nowrap align="right">
						<input id="btnBack" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:back()"
							type="button" value="Exit" name="btnBack" TabIndex='49' /> &nbsp;
					</td>
				</tr>
				<tr>
					<td align="left" colspan="6" valign="top" class="BorderLeft BorderBottom ">&nbsp;
					    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td nowrap align="right" valign="top" class="BorderRight BorderBottom">&nbsp;
						<%if intmode <> 0 or CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "021", strAssoType) then%>
						    <%if ds.Tables(2).Rows.Count > 0 %>
						        <input id="btnDelete" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"
							        runat="server" type="button" value="Delete" name="btnDelete" TabIndex='48' />&nbsp;
						    <%end if%>	
						<%end if%>	
						<%if intmode <> 0 then%>
						    <input id="btnUpdate" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px"
							    runat="server" type="submit"  value="Update" name="btnUpdate" TabIndex='48' />
						<%end if%>
					</td>
				</tr>
				
				<tr>
				    <td nowrap class="BorderLeft BorderRight BorderBottom" style="width:1%">&nbsp;<%=dtAsso.Rows(0).Item("MainDescr")%>&nbsp;</td>
					<td nowrap colspan='6' class=" BorderBottom">&nbsp;
						<%Response.Write("<input id='txtName' name='txtName' type='text' maxLength='100' value='" & dtAsso.Rows(0).Item("DisplayName") & "' readonly class='InputNoBorder' style='width:100%' TabIndex='1'>")%>
					</td>
				</tr>
				<%if strAssoType = "01" %>
				<tr>	
					<td nowrap class="BorderLeft BorderRight BorderBottom" style="width:1%">&nbsp;Department&nbsp;</td>
					<td nowrap colspan='6' class=" BorderBottom">&nbsp;
						<%
						    if strDeptID = "" then
						        strValue = "ALL"
						    else
						        strValue = dtAsso.Rows(0).Item("DeptDescr")
						    end if
						Response.Write("<input id='txtDept' name='txtDept' type='text' maxLength='100' value='" & strValue & "' readonly class='InputNoBorder' style='width:100%' TabIndex='1'>")
						%>
					</td>
				</tr>
				<%end if %>
				
				<tr><td class="FourPX">&nbsp;</td></tr>
			</table>	
			
			<%
			    DisplayProductTree()
            %>			
			<input id="hdReturnPrd" type="hidden" name="hdReturnPrd" />
			<input id="hdReturnCbo" type="hidden" name="hdReturnCbo" />
			<input id="hdChk" type="hidden" name="hdChk" />
			<input type="hidden" id="hidsub" name="hidsub" /> 
			
		</form> 
	</body>
</HTML>
