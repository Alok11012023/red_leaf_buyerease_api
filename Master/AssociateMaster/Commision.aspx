<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.Commision" CodeFile="Commision.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrCommision" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" topmargin="0" leftmargin="0" rightmargin="0" bottommargin="0">
    <div runat="server">
    <script language="javascript">
		
    	function Save()
			{	
				var j, strPrd='', strTextC='', strTextLD='';
				if (document.Form1.hdAssoProduct.length != null)
				    {
				        for(j=0;j<document.Form1.hdAssoProduct.length;j++) //Commission value
                                {
                                   strPrd += document.Form1.hdAssoProduct[j].value + "|";
                                   strTextC += document.Form1.txtST[j].value + "|";
                                   strTextLD +=document.Form1.txtLD[j].value + "|";
                                }
                    }
                 else
                    {
                        strTextC = document.Form1.txtST.value;
                        strTextLD = document.Form1.txtLD.value;
                    }
           
				document.Form1.hdReturnPrd.value = strPrd; 
				document.Form1.hdReturnTextC.value = strTextC; 
				document.Form1.hdReturnTextLD.value = strTextLD; 
				document.Form1.hdChk.value = ((document.Form1.ChkAll.checked) ? 1 : 0);
				return true;
			}
//		
   //------------------------------------------------------------------------------------     
        function CheckClick()
            {
           
                var l;
                if(document.Form1.txtST == null || document.Form1.txtLD == null || document.Form1.hdAssoProduct.length == null) return;
                for(l=1;l<document.Form1.txtST.length;l++) //commission value
                    {
                       document.Form1.txtST[l].disabled = document.Form1.ChkAll.checked; 
                    } 
                for(l=1;l<document.Form1.txtLD.length;l++) //Lead Days
                    {
                       document.Form1.txtLD[l].disabled = document.Form1.ChkAll.checked; 
                    }
                GlobalTextChange();     
            }    
            
        function GlobalTextChange()
            {
                var l;
               
                if(document.Form1.txtST == null || document.Form1.txtLD == null || document.Form1.hdAssoProduct.length == null) return;
               //commission VAlue
               if  (allTrim(document.Form1.txtST[0].value)== '' )  
               document.Form1.txtST[0].value=0;
                checkNumeric(document.Form1.txtST[0]);
                
                //Lead Days
                if  (allTrim(document.Form1.txtLD[0].value)== '' ) document.Form1.txtLD[0].value=0;
                checkInteger(document.Form1.txtLD[0]);
                
                for(l=1;l<document.Form1.txtST.length;l++) 
                    document.Form1.txtST[l].value = document.Form1.txtST[0].value;
                    
                 for(l=1;l<document.Form1.txtLD.length;l++) 
                    document.Form1.txtLD[l].value = document.Form1.txtLD[0].value;
                    

            }        
            
        function CategoryTextChange(obj,flag)
            {
              var l;
              if(document.Form1.txtST == null || document.Form1.txtLD == null || document.Form1.hdAssoProduct.length == null) return;
               if  (allTrim(obj.value)== '' ) 
                    obj.value=0;
               if (flag == '1' )
                    checkInteger(obj);
               else 
                    checkNumeric(obj);
                    
              var xindex=getTextIndex(obj)

              for(l=xindex;l<document.Form1.txtST.length;l++) //SubTeam Cbo
                    {
                       if (document.Form1.hdCategory[l].value == document.Form1.hdCategory[xindex].value )
                        {
                            document.Form1.txtST[l].value =  document.Form1.txtST[xindex].value
                        } 
                        if (document.Form1.hdCategory[l].value == document.Form1.hdCategory[xindex].value )
                        {
                            document.Form1.txtLD[l].value =  document.Form1.txtLD[xindex].value
                        }   
                    }  
            }  
        function SubCategoryTextChange(obj,flag)
            {
              var l;
              if(document.Form1.txtST == null || document.Form1.txtLD == null || document.Form1.hdAssoProduct.length == null) return;
               if  (allTrim(obj.value)== '' ) 
                    obj.value=0;
                if (flag == '1' )
                     checkInteger(obj);
                else 
                     checkNumeric(obj);

              var xindex=getTextIndex(obj)
              for(l=xindex;l<document.Form1.txtST.length;l++) //SubTeam Cbo
                    {
                       if (document.Form1.hdSubCategory[l].value == document.Form1.hdSubCategory[xindex].value )
                        {
                            document.Form1.txtST[l].value =  document.Form1.txtST[xindex].value
                        }
                        if (document.Form1.hdSubCategory[l].value == document.Form1.hdSubCategory[xindex].value )
                        {
                            document.Form1.txtLD[l].value =  document.Form1.txtLD[xindex].value
                        }  
                    }  
            }  
        
        function CheckData(obj,flag)
            {
            if  (allTrim(obj.value)== '' ) obj.value=0;
            if (flag=='1') checkInteger(obj);
             else  checkNumeric(obj);
            }
        function getTextIndex(obj)
			{
			var xarray=eval('document.Form1.'+obj.id);
			
			if (xarray.length==undefined)
			{
				findex=1
			}
			else
			{
				for (i=0;i<xarray.length;i++)
			 	{
			 		if(xarray[i]==obj)
			 			{
			 			findex=i;			
			 			findex++;
			 			}
				}	
			}
		
				return findex -1;
		}     
		         
		function back()
			{
			    //window.opener.document.Form1.btnUpdate.click();
		    	window.close();
			}

		function pload()
			{
			    <%
			    If blnIsAllProduct And dtcommissionProduct.Rows.Count < 1 Then 
			        Response.Write("document.Form1.ChkAll.checked = true;" & vbnewline)
			        Response.Write("CheckClick();" & vbnewline)
			    else if ds.Tables(2).Rows.Count = 1 And dtcommissionProduct.Rows.Count > 1 Then   
			        Response.Write("document.Form1.ChkAll.checked = true;" & vbnewline)
			        Response.Write("CheckClick();" & vbnewline)
			    End If     
			    %>

			    if(<%=intSaveSuccess%>==1 || <%=intDeleteSuccess%>==1){
                    if (GetParentObjectByID('btnUpdate') != null)
                        SetParentAttributeByID('btnUpdate', '', 'click', '');
                    CloseME();
                }
				
				if(document.Form1.txtDept != null) document.Form1.txtDept.focus();

				<%
                    If Not Page.IsPostBack Then
                        Response.Write("   jsSetWindowPosition(780, screen.availHeight - 40, true); " & vbNewLine)
                    End If
				%>
				
			}
		</script>
    </div>
		<form id="Form1" method="post" encType="multipart/form-data" runat="server">
			<% dim strValue as String  %>
			<table cellspacing="0" cellpadding="1" width="100%" border="0">
				<tr class="GroupHead" height="22">
					<td nowrap align="left" colspan="6">
						<A name="Top"> <%=dtAsso.Rows(0).Item("MainDescr")%> Commission Details</A>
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
			
			<table cellspacing="0" cellpadding="0" width="100%" border="0">	
			    <tr class="silver AncHomePage" height="22">
					<td width='15%' valign="middle" align="left" class="BorderLeft BorderBottom">&nbsp;Product(s)</td>
					<td valign="middle" width="5%" align="left" class="BorderBottom">
					   <%Response.Write("<input type='checkbox' id='ChkAll' name='ChkAll' " & IIf(dtcommissionProduct.Rows.Count < 1, "Checked", "") & " " & IIf(dtcommissionProduct.Rows.Count < 1, "disabled", "") & " " & IIf(intMode = 0, "disabled", "") & " value='1' onclick ='CheckClick()' />ALL")%>
					</td>
					<!----------------------------Commission--------------------------------------->
				    <td valign="middle" width="25%" align="right" class="BorderBottom">
					   <%Response.Write("&nbsp;<span class='xxsmall'>Commission <span>")%>
					</td>
					<td align="left" valign="middle" valign="top" class="BorderBottom">
					 
					<%  
					    Response.Write("&nbsp;<input type='text' name='txtST' style='width:90px;text-align:right; height:18' class='XXSmall'  id='txtST' " & IIf(intMode > 0, "", "readonly") & " value=" & Val(intcommissionValue) & " onBlur='GlobalTextChange(this,0)'/>")
					    Response.Write("<span class='xxsmall'>(%)<span>")
		                Response.Write("<input id='hdCategory' name='hdCategory' type='hidden' value=''>")
		                Response.Write("<input id='hdSubCategory' name='hdSubCategory' type='hidden' value=''>")
		                Response.Write("<input id='hdProduct' name='hdProduct' type='hidden' value=''>")
					    Response.Write("<input id='hdAssoProduct' name='hdAssoProduct' type='hidden' value=''>")
					   
					%>
					</td>
					<td align="left" valign="middle" valign="top" class="BorderBottom">
					<%Response.Write("&nbsp;<input type='text' name='txtLD' style='width:90px;text-align:right; height:18' class='XXSmall'  id='txtLD' " & IIf(intMode > 0, "", "readonly") & " value=" & Val(intLeadDays) & " onBlur='GlobalTextChange(this,1)'/>")%>
					 <%Response.Write("&nbsp;<span class='xxsmall'>Lead Days<span>")%>
					</td>
					<!-------------------------------End Lead Days------------------------------------>
				</tr>

			    <% 			        			        
			        Dim intLoop As Integer
			        Dim strCategoryID, strSubCategoryID As String
			        intLoop = 0
			        While intLoop < dtcommissionProduct.Rows.Count        ' Main Loop
			            strCategoryID = dtcommissionProduct.Rows(intLoop).Item("CategoryID")
			            Response.Write("<tr height='22'>")
			            Response.Write("<td colspan='3' class='bg1'>")
			            Response.Write(Replace(Space(5), " ", "&nbsp;"))
			            Response.Write("" & dtcommissionProduct.Rows(intLoop).Item("Category") & "")
			            Response.Write("<input id='hdCategory' name='hdCategory' type='hidden' value='" & dtcommissionProduct.Rows(intLoop).Item("CategoryID") & "'>")
			            Response.Write("<input id='hdSubCategory' name='hdSubCategory' type='hidden' value=''>")
			            Response.Write("<input id='hdProduct' name='hdProduct' type='hidden' value=''>")
			            Response.Write("<input id='hdAssoProduct' name='hdAssoProduct' type='hidden' value=''>")
			            Response.Write("</td>")
			            Response.Write("<td class='bg1'>")
			            Response.Write(Replace(Space(5), " ", "&nbsp;"))
			            Response.Write("<input type='text' name='txtST' style='width:90px;text-align:right; height:18' class='XXSmall bg1'  id='txtST' " & IIf(intMode > 0, "", "readonly") & " value=" & Format(dtcommissionProduct.Rows(intLoop).Item("commission"), "##0.##") & " onBlur='CategoryTextChange(this,0)'/>")
			            Response.Write("<span class='xxsmall'>(%)<span>")
			            Response.Write("</td>")
			            Response.Write("<td class='bg1'>")
			            Response.Write(Replace(Space(5), " ", "&nbsp;"))
			            Response.Write("<input type='text' maxlength='3' name='txtLD' id='txtLD' style='width:90px;text-align:right; height:18' class='XXSmall bg1'   " & IIf(intMode > 0, "", "readonly") & " value=" & Format(dtcommissionProduct.Rows(intLoop).Item("LeadTime"), "##0") & " onBlur='CategoryTextChange(this,1)'/>")
			            Response.Write("</td>")
			            Response.Write("</tr>")

			            While intLoop < dtcommissionProduct.Rows.Count     ' One Category And All SubCategory
			                If strCategoryID <> dtcommissionProduct.Rows(intLoop).Item("CategoryID") Then Exit While
			                strSubCategoryID = dtcommissionProduct.Rows(intLoop).Item("SubCategoryID")

			                Response.Write("<tr height='22'>")
			                Response.Write("<td colspan='3' class='bg4'>")
			                Response.Write(Replace(Space(10), " ", "&nbsp;"))
			                Response.Write("" & dtcommissionProduct.Rows(intLoop).Item("SubCategory") & "")
			                Response.Write("<input id='hdCategory' name='hdCategory' type='hidden' value='" & dtcommissionProduct.Rows(intLoop).Item("CategoryID") & "'>")
			                Response.Write("<input id='hdSubCategory' name='hdSubCategory' type='hidden' value='" & dtcommissionProduct.Rows(intLoop).Item("SubCategoryID") & "'>")
			                Response.Write("<input id='hdProduct' name='hdProduct' type='hidden' value=''>")
			                Response.Write("<input id='hdAssoProduct' name='hdAssoProduct' type='hidden' value=''>")
			                Response.Write("</td>")
			                'Commission Value
			                Response.Write("<td class='bg4'>")
			                Response.Write(Replace(Space(10), " ", "&nbsp;"))
			                Response.Write("<input type='text' name='txtST' style='width:90px;text-align:right; height:18' class='XXSmall bg4'  id='txtST' " & IIf(intMode > 0, "", "readonly") & " value=" & Format(dtcommissionProduct.Rows(intLoop).Item("commission"), "##0.##") & " onBlur='SubCategoryTextChange(this,0)'/>")
			                Response.Write("<span class='xxsmall'>(%)<span>")
			                'Response.Write(" " & FillSubTeam(dtcommissionProduct.Rows(intLoop).Item("SubTeamID"), "bg4", "onchange='SubCategoryCboChange(this)'") & " ")
			                Response.Write("</td>")
			                
			                'Lead Days
			                Response.Write("<td class='bg4'>")
			                Response.Write(Replace(Space(10), " ", "&nbsp;"))
			                Response.Write("<input type='text' name='txtLD' id='txtLD' style='width:90px;text-align:right; height:18' class='XXSmall bg4'" & IIf(intMode > 0, "", "readonly") & " value=" & Format(dtcommissionProduct.Rows(intLoop).Item("LeadTime"), "##0") & " onBlur='SubCategoryTextChange(this,1)'/>")
			                'Response.Write(" " & FillSubTeam(dtcommissionProduct.Rows(intLoop).Item("SubTeamID"), "bg4", "onchange='SubCategoryCboChange(this)'") & " ")
			                Response.Write("</td>")
			                Response.Write("</tr>")

			                While intLoop < dtcommissionProduct.Rows.Count         ' One Category / One SubCategory And All Products
			                    If strCategoryID <> dtcommissionProduct.Rows(intLoop).Item("CategoryID") _
			                   Or strSubCategoryID <> dtcommissionProduct.Rows(intLoop).Item("SubCategoryID") Then Exit While

			                    Response.Write("<tr height='22'>")
			                    Response.Write("<td colspan='3' class='white'>")
			                    Response.Write(Replace(Space(20), " ", "&nbsp;"))
			                    Response.Write("" & dtcommissionProduct.Rows(intLoop).Item("Product") & "")
			                    Response.Write("<input id='hdCategory' name='hdCategory' type='hidden' value='" & dtcommissionProduct.Rows(intLoop).Item("CategoryID") & "'>")
			                    Response.Write("<input id='hdSubCategory' name='hdSubCategory' type='hidden' value='" & dtcommissionProduct.Rows(intLoop).Item("SubCategoryID") & "'>")
			                    Response.Write("<input id='hdProduct' name='hdProduct' type='hidden' value='" & dtcommissionProduct.Rows(intLoop).Item("PrdID") & "'>")
			                    Response.Write("<input id='hdAssoProduct' name='hdAssoProduct' type='hidden' value='" & dtcommissionProduct.Rows(intLoop).Item("AssoProductID") & "'>")
			                    Response.Write("</td>")
			                    'Commission value
			                    Response.Write("<td class='white'>")
			                    Response.Write(Replace(Space(20), " ", "&nbsp;"))
			                    Response.Write("<input type='text' name='txtST' style='width:90px;text-align:right; height:18' class='XXSmall white'  id='txtST' " & IIf(intMode > 0, "", "readonly") & " value=" & Format(dtcommissionProduct.Rows(intLoop).Item("commission"), "##0.##") & " onblur='CheckData(this,0)' />")
			                    Response.Write("<span class='xxsmall'>(%)<span>")
			                    'Response.Write(" " & FillSubTeam(dtcommissionProduct.Rows(intLoop).Item("SubTeamID"), "white") & " ")
			                    Response.Write("</td>")
			                    'Lead Days
			                    Response.Write("<td class='white'>")
			                    Response.Write(Replace(Space(20), " ", "&nbsp;"))
			                    Response.Write("<input type='text' name='txtLD' id='txtLD' maxlength='3' style='width:90px;text-align:right; height:18' class='XXSmall white'   " & IIf(intMode > 0, "", "readonly") & " value=" & Format(dtcommissionProduct.Rows(intLoop).Item("LeadTime"), "##0") & " onblur='CheckData(this,1)'/> ")
			                    'Response.Write(" " & FillSubTeam(dtcommissionProduct.Rows(intLoop).Item("SubTeamID"), "white") & " ")
			                    Response.Write("</td>")
			                    Response.Write("</tr>")

			                    intLoop += 1
			                End While
			            End While
			        End While
				%>
			    <tr><td colspan="5" class="BorderTop FourPX">&nbsp;</td></tr>
			  
			 </table>
			
			<input id="hdReturnPrd" type="hidden" name="hdReturnPrd" />
			<input id="hdReturnTextC" type="hidden" name="hdReturnTextC" />
			<input id="hdReturnTextLD" type="hidden" name="hdReturnTextLD" />
			<input id="hdChk" type="hidden" name="hdChk" />
			<input type="hidden" name="hidsub" id="hidsub" /> 
			
		</form> 
	</body>
</HTML>
