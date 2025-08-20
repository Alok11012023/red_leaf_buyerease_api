<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.AddFinishedGoodItem" CodeFile="AddFinishedGoodItem.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrAddFinishedGoodItem" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pLoad()" style="margin: 0 0 0 0"> 
    <div runat="server">
    <script type="text/javascript" language="javascript">
		
    // =================== Save Validations =========================================================================
		function CallSubmitButton()
		    {
		    
		        var strMsg = '';
		        if(IsBlank(document.Form1.hdProductID.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Product";
		        if(IsBlank(document.Form1.hdItemRef.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Item Ref";
		        if(IsBlank(document.Form1.txtItemDescr.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Item Description";
		        if(getInteger(document.Form1.hdItemColor.value) == 1 && IsBlank(document.Form1.txtColor.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Color";
		        if(getNumeric(document.Form1.hdItemSize.value) == 1 && IsBlank(document.Form1.hdItemID.value) && IsBlank(document.Form1.cboSizeString.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Size Group";
		           alert(strMsg);  
                if( !IsBlank(strMsg) )
                      {
                          alert(strMsg + " are not specified\n\nCannot proceed with purchase order.");
                          return false;
                      }
                if ( !IsBlank(document.Form1.hdItemID.value) && ( getInteger(document.Form1.hdItemColor.value) != 1 || !IsBlank(document.Form1.hdColorID.value)) )
                    {
                        ProceedWithPO(document.Form1.hdItemID.value, document.Form1.hdColorID.value);
                        return false;
                    }
                if ( IsBlank(document.Form1.hdItemID.value) )
	                {
	                    <%
	                        if Not CommonFxn.GetOption("301061001") Then
                                  Response.Write("alert('You do not have rights to add a NEW Item');" & vbNewLine)
                                  Response.Write("return false;" & vbNewLine)
	                        End If
	                    %>
	                    if(!confirm('Please confirm if you want to add a NEW Item?')) return false;
	                } 
                if ( getInteger(document.Form1.hdItemColor.value) == 1 && IsBlank(document.Form1.hdColorID.value) )
	                {
	                    <%
	                        if Not CommonFxn.GetOption("301085001", "010|") Then
                                  Response.Write("alert('You do not have rights to add a NEW Color');" & vbNewLine)
                                  Response.Write("return false;" & vbNewLine)
	                        End If
	                    %>
	                    if(!confirm('Please confirm if you want to add a NEW Color?')) return false;
	                } 
		        return true;
		    }
    // =================== End - Save Validations ===================================================================

    // =================== Form Level Function ======================================================================
        function ProductSelected()
            {
               if (IsBlank(document.Form1.hdProduct2.value)) return;
               
               document.Form1.hdProduct.value = document.Form1.hdProduct2.value;
               document.Form1.hdProduct2.value = '';
               
                strItemDs = document.Form1.hdProductID.value;
                arrIDs = strItemDs.split('|');
                document.Form1.hdProductID.value = arrIDs[0];
                if (arrIDs.length > 1) document.Form1.hdItemColor.value = getInteger(arrIDs[1]);
                if (arrIDs.length > 2) document.Form1.hdItemSize.value = getInteger(arrIDs[2]);
                
                // Reset Item
               LoadItemDetails(2);
            }

        function ItemSelected()
            {
   
               if (IsBlank(document.Form1.hdItemRef2.value)) return;
          
               document.Form1.hdItemRef.value = document.Form1.hdItemRef2.value;
               document.Form1.hdItemRef2.value = '';
               
               strItemDs = document.Form1.hdItemID.value;
               arrIDs = strItemDs.split('|');
               document.Form1.hdItemID.value = arrIDs[0];
               if (arrIDs.length > 2)  document.Form1.hdItemSize.value = arrIDs[2];
               LoadItemDetails(0);
            } 

        function LoadItemDetails(jCalledFrom)
            {
                var jItemString="", jItemRef, IsNewItem=true;
                if(jCalledFrom > 0) jItemRef = document.Form1.hdItemRef.value;
                    else jItemRef = document.Form1.hdItemID.value;
                jItemString = AddFinishedGoodItem.GetItemDetails( jItemRef, jCalledFrom).value;
                
                if (!IsBlank(jItemString))
                    {
                        arrItem = jItemString.split('|');
                        if(arrItem.length > 5) IsNewItem = false;
                        if(jCalledFrom == 2 && !IsBlank(document.Form1.hdProductID.value) && allTrim(arrItem[3]) != allTrim(document.Form1.hdProductID.value))
                            IsNewItem = true;
                    }
                
                if(IsNewItem)
                    {
                        document.Form1.hdItemID.value = '';
                        SetColorApplicability();
                        SetSizeApplicability();
                        SetItemDescrApplicability();
                        return;
                    }

                document.Form1.hdItemID.value = arrItem[0]  + '|' ;
                document.Form1.hdItemRef.value = arrItem[1];
                document.Form1.txtItemDescr.value = arrItem[2];
                if(jCalledFrom < 2)
                    {
                        document.Form1.hdProductID.value = arrItem[3];
                        document.Form1.hdProduct.value = arrItem[4];
                        document.Form1.hdItemColor.value = getInteger(arrItem[5]);
                        document.Form1.hdItemSize.value = getInteger(arrItem[6]);
                    }
                SetColorApplicability();
                SetSizeApplicability();
                SetItemDescrApplicability();
            } 

        function SetColorApplicability()
            {
                trColor.style.visibility = ( (getNumeric(document.Form1.hdItemColor.value) == 1) ? "" : "hidden");
            } 
        function SetSizeApplicability()
            {
               trSize.style.visibility = ( (getNumeric(document.Form1.hdItemSize.value) == 1 && IsBlank(document.Form1.hdItemID.value)) ? "" : "hidden");
            } 

        function SetItemDescrApplicability()
            {   
                document.Form1.txtItemDescr.readOnly = !IsBlank(document.Form1.hdItemID.value);
                document.Form1.txtItemDescr.style.cursor = ( IsBlank(document.Form1.hdItemID.value) ? '' : 'pointer' );
                tdItem.innerHTML = ( IsBlank(document.Form1.hdItemID.value) && !IsBlank(document.Form1.hdItemRef.value) ? '<sup>New</sup>' : '&nbsp;');
            } 

        function ColorFed()
            {
                var jColorString='';
                
                jColorString = AddFinishedGoodItem.GetColorID(document.Form1.txtColor.value,"").value;


                arrColor = jColorString.split('|!|');
                if(arrColor.length > 1)
                    {
                        if(!IsBlank(arrColor[1])) document.Form1.txtColor.value = arrColor[0];
                        document.Form1.hdColorID.value = arrColor[1];
                    }
                tdColor.innerHTML = ( IsBlank(document.Form1.hdColorID.value) && !IsBlank(document.Form1.txtColor.value) ? '<sup>New</sup>' : '&nbsp;');
            }
    // =================== End - Form Level Functions ===============================================================

    // =================== Help & masters ===========================================================================
	    function OpenItemHelp(jHelpID, TxtText, txtID)
	        {
                window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/MadeUpHelpList.aspx?HelpNo=70&IdField="+txtID+"&TextField="+TxtText+"&ProdID="+document.Form1.hdProductID.value+"&TextAlso=T&FieldIndex=-1");
	        }

		function OpenHelp(jHelpID, TxtText, txtID)
		    {
    		  window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }

		function CallForms(jNo)
		    {
		       switch (jNo) {
    		        case 6 :        // Item Master NAV
    		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
    		        case 61 :        // Item Master Entry
    		            if(IsBlank(document.Form1.hdItemID.value)) return;
    		            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + document.Form1.hdItemID.value + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
    		        case 7 :        // Color Help - General Master
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/General/GenRight.aspx?OptionId=301085000&GenID=010&GenTypeID=05&Param=","_blank","toolbar=no, status=yes, scrollbars");
		        	        break;		
    		        case 8 :        // Product Help - General Master
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/General/GenRight.aspx?OptionId=301085000&GenID=035&GenTypeID=05&Param=","_blank","toolbar=no, status=yes, scrollbars");
		        	        break;		
		        	case 9 :        // Size Help - General Master
		                    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/General/GenRight.aspx?OptionId=301085000&GenID=025&GenTypeID=05&Param=","_blank","toolbar=no, status=yes, scrollbars");
		        	        break;	
    		        default:	
        		            break;	
    		        }		
		    }	
    // =================== End - Help & masters =====================================================================
    
		function ProceedWithPO(jItemID, jColorID)
			{
			    selectme(jItemID,jColorID);
			}
			       
		function selectme(pRowID,jColorID) 
			{
//			    alert(pRowID);
			    if(window.opener != null && window.opener.document.Form1 != null && window.opener.Form1.<%=HelpTextfield & iif(FieldIndex>0-1,"[" & FieldIndex & "]","")%> != null)
				    {
			            window.opener.Form1.<%=HelpTextfield & iif(FieldIndex>0-1,"[" & FieldIndex & "]","")%>.value=pRowID;
		                window.opener.Form1.<%=HelpIdfield & iif(FieldIndex>0-1,"[" & FieldIndex & "]","")%>.value=jColorID;
		                window.opener.Form1.<%=HelpTextfield & iif(FieldIndex>0-1,"[" & FieldIndex & "]","")%>.focus();
		                window.close();
			        }
			    else
			        {
			            window.returnValue=pRowID;
			            window.close();
			            return;
			        }

			}
			

		function Close()
			{
				window.close();
			}
		function pLoad()
			{
			    <%
			        If intCloseMe = 1 Then
			            Response.Write("ProceedWithPO('" & strItemID & "', '" & strColorID & "');" & vbNewLine)
			            Response.Write("return;" & vbNewLine)
			        End If
			    %>

                SetColorApplicability();
                SetSizeApplicability();
                SetItemDescrApplicability();

                <%
	                If Not Page.IsPostBack Then
        	                Response.Write("   jsSetWindowPosition(560, 480, true);" & vbNewLine)
	                End If
                %>
			}
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<table cellpadding="2" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' height='22'>
					<td nowrap align="left" colspan="3">Add Item to Purchase Order&nbsp;</td>
					<td noWrap colspan="2" align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()" />&nbsp;
					</td>
				</tr>
		        <%If lblErrorMsg.Visible Then%>
				    <tr height='26'>
					    <td align="left" colspan="5" valign="top" class="BorderLeft BorderBottom" align="left">&nbsp;
						    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					    </td>
				    </tr>
		        <%End If%>

                <tr>
				    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<a id="LblProduct" class="AncHomePage" href="javascript:CallForms(8)">Product</a>&nbsp;
				    </td>
				    <td colspan="2" class="BorderBottom">
				    <%
				        Response.Write("<input type='text' id='hdProduct' name='hdProduct' value='" & Replace(strProdName, "'", "&#39;") & "' readonly class='InputNoBorder' style='width:100%' TabIndex='71' />")
				        Response.Write("<input type='hidden' id='hdProductID' name='hdProductID' value='" & strProdID & "' />")
				        Response.Write("<input type='text' id='hdProduct2' name='hdProduct2' value='' style='width:0px; height: 0px' onfocus='ProductSelected()' TabIndex='72' />")
				        Response.Write("<input type='hidden' id='hdItemColor' name='hdItemColor' value='" & intIsColor & "' />")
				        Response.Write("<input type='hidden' id='hdItemSize' name='hdItemSize' value='" & intIsSize & "' />")
				    %>    
				    </td>
				    <td colspan="2" class="BorderRight BorderBottom">
			        <%
			            If intMode >= 0 Then
			                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "779" & Chr(34) & ", " & Chr(34) & "hdProduct2" & Chr(34) & ", " & Chr(34) & "hdProductID" & Chr(34) & ")' alt='Select Product' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
			            End If
				    %>
				    </td >	
			    </tr>
                <tr>
				    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<a class="AncHomePage" href="javascript:CallForms(6)">Item Ref.</a>&nbsp;</td>
				    <td colspan="2" class="BorderBottom">
				    <%
				        Response.Write("<input type='text' id='hdItemRef' name='hdItemRef' value='" & Replace(strItemRef, "'", "&#39;") & "' class='InputNoBorder' onchange='LoadItemDetails(1)' style='width:100%' TabIndex='31' />")
				        Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='" & strItemID & "' />")
				        Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px' onfocus='ItemSelected()' TabIndex='73' />")
				    %>    
				    </td>
				    <td width='1%' class="BorderBottom">
			        <%
			            If intMode >= 0 Then
			                Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "234" & Chr(34) & ", " & Chr(34) & "hdItemRef2" & Chr(34) & ", " & Chr(34) & "hdItemID" & Chr(34) & ")' alt='Select Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='93' />")
			            End If
				    %>
				    </td>
				    <td class="BorderRight BorderBottom ErrorMessage" id='tdItem'>&nbsp;</td>	
			    </tr>
                <tr>
				    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="top">&nbsp;Item<br />&nbsp;Description&nbsp;
				    </td>
				    <td colspan="4" class="BorderBottom">
				        <%
				            Response.Write("<textarea id='txtItemDescr' onclick='javascript:CallForms(61)' name='txtItemDescr' rows='4' cols='108' class='inputNoBorder' style='width:100%; cursor: pointer' onblur='javascript:CheckTextAreaLength(this,255)' " & IIf(intMode = 0, " readOnly ", "") & " TabIndex='35'>" & Replace(Replace(Replace(strItemDescr, "'", "&#39;"), Chr(10), ""), Chr(13), "") & "</textarea>")
				        %>
				        
				    </td>
			    </tr>
                <tr id="trColor">
				    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<a class="AncHomePage" href="javascript:CallForms(7)">Color</a>&nbsp;
				    </td>
				    <td colspan="2" class="BorderBottom">
				    <%
				        Response.Write("<input  type='text' id='txtColor' name='txtColor' value='" & Replace(strColorDescr, "'", "&#39;") & "' class='InputNoBorder' onchange='ColorFed()' style='width:100%' TabIndex='38' />")
				        Response.Write("<input type='hidden' id='hdColorID' name='hdColorID' value='" & strColorID & "' />")
				    %>    
				    </td>
				    <td width='1%' class="BorderBottom">
			        <%	
			        			            
			            If intmode > 0 Then
			                Response.Write("<img style='CURSOR: pointer' onclick='javascript:OpenHelp(" & Chr(34) & "252" & Chr(34) & ", " & Chr(34) & "txtColor" & Chr(34) & ", " & Chr(34) & "hdColorID" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelpColor' TabIndex='95' />")
			            End If
				    %>
				    </td>
				    <td class="BorderRight BorderBottom ErrorMessage" id='tdColor'>&nbsp;</td>	
			    </tr>
		        <tr id="trSize">
			        <td class="BorderLeft BorderTop BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<a class="AncHomePage" href="javascript:CallForms(9)">Size Group</a>&nbsp;
			        </td>
			        <td colspan="3" class="BorderTop BorderBottom">
			            <asp:dropdownlist id='cboSizeString' runat='server' height='22' width='100%' Font-Size='X-Small'  TabIndex='39' />
			        </td>
			        <td class="BorderRight BorderTop BorderBottom ErrorMessage">&nbsp;</td>	
		        </tr>	    

			    <tr><td colspan="5" class="FourPX" nowrap>&nbsp;</td></tr>
			    
		        <tr>
		            <td colspan="5" align="center" nowrap>&nbsp;
				        <input type="submit" name="btnSubmit" id="btnSubmit" value = 'Select Item' runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 100px; HEIGHT: 22px" TabIndex='45' />
			        </td>
		        </tr>

			    <tr><td colspan="5" class="FourPX" nowrap>&nbsp;</td></tr>
			    <tr>
			        <td align="left" colspan="5" valign="top" class="silver XXSmall BorderPageBottom">
					    &nbsp;Use the above links to navigate to the respective masters and add particular(s).<br />
					    &nbsp;Refresh the page to proceed further.
				    </td>
			    </tr>
			</table>
		</form>
	</body>
</html>
