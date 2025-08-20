<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.SmplAddEntry" CodeFile="SmplAddEntry.aspx.vb" EnableEventValidation="false" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSmplAddEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pLoad()" style="margin-top:0;margin-left:0;margin-right:0;margin-bottom:0"> 
    <div runat="server">
    <script type="text/javascript" language="javascript">
		
		var cboDept_2id='<%=cboDept_2.ClientID %>';
		var cboCustomer_2id='<%=cboCustomer_2.ClientID %>';
		var cboMRTeam_2id='<%=cboMRTeam_2.ClientID %>';
		var cboTeam_2id='<%=cboTeam_2.ClientID %>';
		var cboSizeString_2id='<%=cboSizeString_2.ClientID %>';
		
    // =================== Save Validations =========================================================================
		function CallSubmitButton()
		    {
		        var strMsg = '';
                <% If blnShowVendor Then%>
		            if(IsBlank(document.Form1.hdVendor.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Vendor";
                <% End If %>
		        if(IsBlank(document.Form1.hdProductID.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Product";
		        if(IsBlank(document.Form1.hdItemRef.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "<%=strItemRefCaption%>";
		        if(IsBlank(document.Form1.txtItemDescr.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Item Description";
		        if(getInteger(document.Form1.hdItemColor.value) == 1 && IsBlank(document.Form1.txtColor.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Color";
		        if(getNumeric(document.Form1.hdItemSize.value) == 1 && IsBlank(document.Form1.hdItemID.value) && IsBlank(document.Form1.cboSizeString.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Size Group";

                if( !IsBlank(strMsg) )
                      {
                          alert(strMsg + " are not specified\n\nCannot generate Sample Request");
                          return false;
                      }

                if (IsBlank((document.Form1.hdItemID.value)))
	                {
	                    <%
	                        if Not CommonFxn.GetOption("301061001") Then
                                  Response.Write("alert('You do not have rights to add a NEW Item');" & vbNewLine)
                                  Response.Write("return false;" & vbNewLine)
	                        End If
	                    %>
	                    if(!confirm('Please confirm if you want to add a NEW Item?')) return false;
	                }                      

                if (getInteger(document.Form1.hdItemColor.value) == 1 && IsBlank((document.Form1.hdColorID.value)))
	                {
	                    <%
	                        if Not CommonFxn.GetOption("301085001", "010|") Then
                                  Response.Write("alert('You do not have rights to add a NEW Color');" & vbNewLine)
                                  Response.Write("return false;" & vbNewLine)
	                        End If
	                    %>
	                    if(!confirm('Please confirm if you want to add a NEW Color?')) return false;
	                }                      
		        document.Form1.cboDept.disabled = false;
		        return true;
		    }
    // =================== End - Save Validations ===================================================================

    // =================== Customer Combo ===========================================================================
			function Buy(id, id_type, buy)
				{
					this.id = id;
					this.id_type = id_type;
					this.buy = buy;
					
				}
			BuyArray = new Array(
                <%
    				Dim i as integer
	    			If (cboMRTeam.Items.Count > 0 And cboTeam.SelectedValue <> "" And CommonFxn.User.ContactType = 0 ) OR CommonFxn.User.ContactType = 2 Then 
				        If Not isNothing(dtCust) then 
				            For i = 0 to dtCust.Rows.Count - 1
					            Response.Write("new Buy(" & Chr(34) & dtCust.Rows(i).Item("CustomerID") & Chr(34) & "," _
					                & Chr(34) & dtCust.Rows(i).Item("DeptID") & Chr(34) & "," _
					                & Chr(34) & dtCust.Rows(i).Item("DeptDescr") & Chr(34) & ")" _
					                & Iif(i <> dtCust.Rows.Count - 1, ", ", "") )
				            Next
				        End If
				    End If
				   %>
				);

		function Customer(xobj)
		    {
		        var j=0;
		        var sel_type_index;
	            sel_type_index = xobj;
				var temp;
				for (i = document.Form1.cboDept.options.length; i >= 0; i--) 
				    document.Form1.cboDept.options[i] = null; 
				

				for (i=0;i<BuyArray.length;i++)
					{
						if(BuyArray[i].id==sel_type_index)
						{
							document.Form1.cboDept.options[j] = new Option(BuyArray[i].buy);	
				            document.Form1.cboDept.options[j].value = BuyArray[i].id_type;
				            if(BuyArray[i].id_type == '<%=strDeptID%>')
				                document.Form1.cboDept.selected = true;
				            //alert(BuyArray[i].id_type);
				            j++;
						}
					}
				document.Form1.cboDept.disabled = (document.Form1.cboDept.options.length < 2 || !IsBlank("<%=Trim(strSrcSRID) %>") )
		    }
    // =================== End - Customer Combo =====================================================================

    // =================== Form Level Function ======================================================================
            function changeCboDept_1_OnLoad()
            {
                if(document.Form1.cboDept_1 != null && document.Form1.cboDept_1.options.length>0)
                    changeCboDept_1(document.Form1.cboDept_1.value);
            }
            
            function changeCboDept_1(SelectedDept)
            {
                VendorList=SmplAddEntry.LoadVendorsForCustomersDepts(SelectedDept).value;
                
              var cbo=document.getElementById('cboVendor_1');
               var optlen=cbo.options.length;
            
               for (i = cbo.options.length; i >= 0; i--) 
				    cbo.options[i] = null; 
			
               var VendorListArr=VendorList.split('!') ;
               for(i=1;i<VendorListArr.length;i++)
               {
                var optionarr=VendorListArr[i].split('^');
                //alert(optionarr);
                    cbo.options[i-1] = new Option(optionarr[0]);	
	                cbo.options[i-1].value =optionarr[1] ;
               }
            
               FillMR('<%=CommonFxn.User.ContactID %>',SelectedDept);
            }
    
            function changeCboCustomer_2_OnLoad()
            {
                    var cbo=document.getElementById('cboCustomer_2');
                if(cbo!= null && cbo.options.length>0)
                {
                 
                   FillDepts(cbo.value)
                }
            }
            function FillDepts(selectedCustomer)
            {
               
               DeptList= SmplAddEntry.LoadVendorsCustomersDepts(selectedCustomer).value;
               
               var cbo=document.getElementById(cboDept_2id);
               var optlen=cbo.options.length;
            
               for (i = cbo.options.length; i >= 0; i--) 
				    cbo.options[i] = null; 
			
               var DeptListArr=DeptList.split('!') ;
               for(i=1;i<DeptListArr.length;i++)
               {
                var optionarr=DeptListArr[i].split('^');
                //alert(optionarr);
                    cbo.options[i-1] = new Option(optionarr[0]);	
	                cbo.options[i-1].value =optionarr[1] ;
               }
               if (cbo.options.length>0)
               {
                
                    FillMR(selectedCustomer,cbo.options[0].value);
               }
               else
               {
                    FillMR(selectedCustomer,'')
               }
            }
            function changeCboDept_2(selectedDept)
            {
                var cbo=document.getElementById(cboCustomer_2id);
                
                FillMR(cbo.value,selectedDept)
            
            }
            function FillMR(selectedCustomer,selectedDept)
            {
               
                MRList= SmplAddEntry.LoadCustomersMRData(selectedCustomer,selectedDept).value;
               
               <%if CommonFxn.User.ContactType = 2 then %>
               var cbo=document.getElementById(cboMRTeam_2id);
               <%else %>
               var cbo=document.getElementById('cboMR_1');
               <%end if %>
               var optlen=cbo.options.length;
            
               for (i = cbo.options.length; i >= 0; i--) 
				    cbo.options[i] = null; 
			
               var MRListArr=MRList.split('!') ;
               for(i=1;i<MRListArr.length;i++)
               {
                var optionarr=MRListArr[i].split('^');
                //alert(optionarr);
                    cbo.options[i-1] = new Option(optionarr[0]);	
	                cbo.options[i-1].value =optionarr[1] ;
               }
              
           
             if (cbo.options.length>0) changecboMR_1(cbo.value);
             
            
            }
             function changecboMR_1(selectedMR)
            {
             
                FillTeams(selectedMR);
            }
             
             function changecboMRTeam_2(selectedDept)
            {
                var cbo=document.getElementById(cboCustomer_2id);
                
                FillMR(cbo.value,selectedDept)
            
            }
            
            function FillTeams(selectedMR)
            {
                
            MRList= SmplAddEntry.LoadMRsTeamData(selectedMR).value;
                <%if CommonFxn.User.ContactType = 2 then %>
               var cbo=document.getElementById(cboTeam_2id);
                <%else %>
               var cbo=document.getElementById('cboMRTeam_1');
               <%end if %>
               
               var optlen=cbo.options.length;
            
               for (i = cbo.options.length; i >= 0; i--) 
				    cbo.options[i] = null; 
			
               var MRListArr=MRList.split('!') ;
               for(i=1;i<MRListArr.length;i++)
               {
                var optionarr=MRListArr[i].split('^');
                //alert(optionarr);
                    cbo.options[i-1] = new Option(optionarr[0]);	
	                cbo.options[i-1].value =optionarr[1] ;
               }
               
            
            
            }
    
    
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
                jItemString = SmplAddEntry.GetItemDetails( jItemRef, jCalledFrom).value;
                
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

                document.Form1.hdItemID.value = arrItem[0];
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
                
                jColorString = SmplAddEntry.GetColorID(document.Form1.txtColor.value,"").value;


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
	          var jSearchON='';
	          if(!IsBlank(document.Form1.hdProductID.value))
	            jSearchON = "ItemMst.ProdID='" +document.Form1.hdProductID.value +"'";
              window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T&searchon="+jSearchON+"","_blank");
	        }

		function OpenHelp(jHelpID, TxtText, txtID)
		    {
    		  window.open("../helps/HelpForm.aspx?HelpNo=" + jHelpID + "&IdField="+txtID+"&TextField="+TxtText+"&TextAlso=T","_blank","toolbars=no, scrollbars, status=no, width=450, height=360");
		    }
		    function callProfile(type,id)
		    {
		    if(type==1)
                window.open("../Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+id+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");		    
                else
                window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+id+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
		    }
		    

		function CallForms(jNo)
		    {
		        var jVal;
		       switch (jNo) {
    		        case 1 :        // MR Team NAV
    		            window.open("../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=01&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		   	        break;
    		        case 2 :        // Team NAV
    		            window.open("../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=99&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 3 :        // Customer NAV
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 4 :        // Customer Entry
    		            <%
    		                If CommonFxn.User.ContactType = 1 Then
    		                    Response.Write("jVal = '" & CommonFxn.User.ContactID & "';" & vbNewLine)
    		                ElseIf CommonFxn.User.ContactType = 2 Then
    		                    Response.Write("jVal = document.Form1.cboCustomer_2.value;" & vbNewLine)
    		                Else
    		                    Response.Write("jVal = document.Form1.cboCustomer.value;" & vbNewLine)
    		                End If
    		            %>
    		            window.open("../Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jVal+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 5 :        // Vendor NAV
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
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
    
		function Close()
			{
				window.close();
			}

		function pLoad()
			{
				if(<%=intCloseMe%>==1)	
					parent.location = "SmplEntry.aspx?OptionID=<%=strOptionID %>&intmode=2&pRowID=<%=strpRowID%>";
					
				if(<%=cboMRTeam.Items.Count%> > 0) Customer(document.Form1.cboCustomer.value);
				
				<%if CommonFxn.User.ContactType = 1  then %>
                    changeCboDept_1_OnLoad();
                <%end if %>    
                <%if CommonFxn.User.ContactType = 2  then %>
                    changeCboCustomer_2_OnLoad();
                <%end if %>  
                SetColorApplicability();
                SetSizeApplicability();
                SetItemDescrApplicability();

                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(560, 560, true);" & vbNewLine)
	                End If
                %>
			}
			function ValidateEntry()
			{
			    
			    <%if CommonFxn.User.ContactType = 2 %>
			    var cboTeam=document.getElementById(cboTeam_2id);
			    var cboCustomer=document.getElementById(cboCustomer_2id);

			    var cboDept=document.getElementById(cboDept_2id);
			    var cboMRTeam=document.getElementById(cboMRTeam_2id);
			    var cboSizeString=document.getElementById(cboSizeString_2id);
			    if(cboTeam.options.length==0 || cboCustomer.options.length==0)
			        return false;
			    else
			        {
			        var strMsg = '';
                     <% If blnShowVendor Then%>
		                if(IsBlank(document.Form1.hdVendor.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Vendor";
                     <% End If %>
			    <%else %>
			    var cboTeam=document.getElementById('cboMR_1');
			    var cboCustomer=document.getElementById('hdCustomerID');

			    var cboDept=document.getElementById('cboDept_1');
			    var cboMRTeam=document.getElementById('cboMRTeam_1');
			    var cboSizeString=document.getElementById(cboSizeString_2id);
			    if(cboTeam.options.length==0 || cboCustomer.length==0)
			        return false;
			    else
			        {
			        var strMsg = '';
		        if(IsBlank(document.Form1.hdCustomer.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Customer";
			    <%end if%>
		        if(IsBlank(document.Form1.hdProductID.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Product";
		        if(IsBlank(document.Form1.hdItemRef.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "<%=strItemRefCaption%>";
		        if(IsBlank(document.Form1.txtItemDescr.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Item Description";
		        if(getInteger(document.Form1.hdItemColor.value) == 1 && IsBlank(document.Form1.txtColor.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Color";
		        if(getNumeric(document.Form1.hdItemSize.value) == 1 && IsBlank(document.Form1.hdItemID.value) && IsBlank(document.Form1.cboSizeString.value)) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + "Size Group";

                if( !IsBlank(strMsg) )
                      {
                          alert(strMsg + " are not specified\n\nCannot generate Sample Request");
                          return false;
                      }

                if (IsBlank((document.Form1.hdItemID.value)))
	                {
	                    <%
	                        if Not CommonFxn.GetOption("301061001") Then
                                  Response.Write("alert('You do not have rights to add a NEW Item');" & vbNewLine)
                                  Response.Write("return false;" & vbNewLine)
	                        End If
	                    %>
	                    if(!confirm('Please confirm if you want to add a NEW Item?')) return false;
	                }                      

                if (getInteger(document.Form1.hdItemColor.value) == 1 && IsBlank((document.Form1.hdColorID.value)))
	                {
	                    <%
	                        if Not CommonFxn.GetOption("301085001", "010|") Then
                                  Response.Write("alert('You do not have rights to add a NEW Color');" & vbNewLine)
                                  Response.Write("return false;" & vbNewLine)
	                        End If
	                    %>
	                    if(!confirm('Please confirm if you want to add a NEW Color?')) return false;
	                }                      
	                 <%if CommonFxn.User.ContactType = 2 then %>
		                document.Form1.cboDept_2.disabled = false;
		            <%end if %>
		            <%if CommonFxn.User.ContactType = 1 then %>
		                document.Form1.cboDept_1.disabled = false;
		            <%end if %>

		        return true;
			        
			        
			        }
			
			}
			
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
		
			<table cellpadding="2" cellspacing="0" width="100%" border="0">
				<tr class='GroupHead' height='22'>
					<td nowrap align="left" colspan="3"><%=CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & "Details"%></td>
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
		       
		       <%if CommonFxn.User.ContactType = 0 then  %>
				<tr>
					<td width='10%' class="BorderLeft BorderRight BorderBottom" width="2%" nowrap align="left">&nbsp;<a href="javascript:CallForms(1)" id="aMRTeam" class="AncHomePage">MR Team</a>&nbsp;
					</td>
					<td width='90%' colspan="4" class="BorderRight BorderBottom">
						<asp:DropDownList id="cboMRTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="11" AutoPostBack=true ></asp:DropDownList>
					</td>			
				</tr>

				<%If cboMRTeam.Items.Count > 0 AndAlso blnShowCustomer Then%>
				    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;<a href="javascript:CallForms(2)" id="aTeam" class="AncHomePage">Team</a>&nbsp;
					    </td>
					    <td colspan="4" class="BorderRight BorderBottom">
						    <asp:dropdownlist id="cboTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="12" AutoPostBack=false ></asp:Dropdownlist>
					    </td >	
				    </tr>
				    <tr>				
					    <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;<a href="javascript:CallForms(3)" id="aCustomer" class="AncHomePage">Customer</a>&nbsp;</td>
					    <td width='40%' class="BorderRight BorderBottom" width="25%">
						    <asp:DropDownList id="cboCustomer" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="16" onchange='javascript:Customer(this.value)'></asp:Dropdownlist>
					    </td>
					    <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="25%" align="left">&nbsp;<a href="javascript:CallForms(4)" id="aDept" class="AncHomePage" >Department</a>&nbsp;</td>
					    <td width='40%' colspan="2" class="BorderRight BorderBottom" width="25%">
						    <%
						        Response.Write("<select name='cboDept' style='FONT-SIZE: x-small; WIDTH: 100%; COLOR: black; FONT-FAMILY: Verdana, Arial' TabIndex='17' ></select>")
					        %>
					    </td>
                    </tr>	
                    <% If blnShowVendor Then%>
                        <tr>
					        <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">
                                &nbsp;<a id="LblVendor" class="AncHomePage" href="javascript:CallForms(5)">Vendor</a>&nbsp;</td>
					        <td colspan="2" class="BorderBottom">
					        <%
					            Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='" & Replace(strVendorName, "'", "&#39;") & "' readonly class='InputBorder Questions Bold' style='width:100%' TabIndex='68' />")
					        %>    
					        </td>
					        <td colspan="2" class="BorderRight BorderBottom">
				            <%
				                If intMode <> 0 Then
				                    Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & IIf(IsAbbrv, "217", "209") & Chr(34) & ", " & Chr(34) & "hdVendor" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ")' alt='Select Vendor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='78' />")
				                End If
				                Response.Write("<input type='hidden' id='hdVendorID' name='hdVendorID' value='" & strVendorID & "' />")
					        %>
					        </td >	
				        </tr>
				    <% End If %>
                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">
                            &nbsp;<a id="LblProduct" class="AncHomePage" href="javascript:CallForms(8)">Product</a>&nbsp;</td>
					    <td colspan="2" class="BorderBottom">
					    <%
					        Response.Write("<input type='text' id='hdProduct' name='hdProduct' value='" & Replace(strProdName, "'", "&#39;") & "' readonly class='InputBorder Questions' style='width:100%' TabIndex='71' />")
					    %>
                        </td>
					    <td colspan="2" class="BorderRight BorderBottom">
				        <%
				            If intMode <> 0 Then
				                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "779" & Chr(34) & ", " & Chr(34) & "hdProduct2" & Chr(34) & ", " & Chr(34) & "hdProductID" & Chr(34) & ")' alt='Select Product' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
				            End If
				            Response.Write("<input type='hidden' id='hdProductID' name='hdProductID' value='" & strProdID & "' />")
				            Response.Write("<input type='text' id='hdProduct2' name='hdProduct2' value='' style='width:0px; height: 0px' onfocus='ProductSelected()' TabIndex='72' />")
				            Response.Write("<input type='hidden' id='hdItemColor' name='hdItemColor' value='" & intIsColor & "' />")
				            Response.Write("<input type='hidden' id='hdItemSize' name='hdItemSize' value='" & intIsSize & "' />")
					    %>
                        </td>	
				    </tr>
                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<a class="AncHomePage" href="javascript:CallForms(6)"><%=strItemRefCaption%></a>&nbsp;</td>
					    <td colspan="2" class="BorderBottom">
					    <%
					        Response.Write("<input type='text' id='hdItemRef' name='hdItemRef' value='" & Replace(strItemRef, "'", "&#39;") & "' class='InputBorder Questions Bold' onchange='LoadItemDetails(1)' style='width:100%' TabIndex='31' />")
					    %>
                        </td>
					    <td width='1%' class="BorderBottom">
				        <%
				            If intMode > 0 Then
				                Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "234" & Chr(34) & ", " & Chr(34) & "hdItemRef2" & Chr(34) & ", " & Chr(34) & "hdItemID" & Chr(34) & ")' alt='Select Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='93' />")
				            End If
				            Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='" & strItemID & "' />")
				            Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px' onfocus='ItemSelected()' TabIndex='73' />")
					    %>
					    </td>
					    <td class="BorderRight BorderBottom ErrorMessage" id='tdItem'>&nbsp;</td>	
				    </tr>
                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom Questions" width="2%" valign="top">&nbsp;Item<br />&nbsp;Description&nbsp;
					    </td>
					    <td colspan="4" class="BorderBottom">
					        <%
					            Response.Write("<textarea id='txtItemDescr' onclick='javascript:CallForms(61)' name='txtItemDescr' rows='4' cols='108' class='inputBorder Questions' style='width:100%; cursor: pointer' onblur='javascript:CheckTextAreaLength(this,255)' " & IIf(intmode = 0, " readOnly ", "") & " TabIndex='35'>" & Replace(Replace(Replace(strItemDescr, "'", "&#39;"), Chr(10), ""), Chr(13), "") & "</textarea>")
					        %>
					        
					    </td>
				    </tr>
                    <tr id="trColor">
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<a class="AncHomePage" href="javascript:CallForms(7)">Color</a>&nbsp;
					    </td>
					    <td colspan="2" class="BorderBottom">
					    <%
					        Response.Write("<input  type='text' id='txtColor' name='txtColor' value='" & Replace(strColorDescr, "'", "&#39;") & "' class='InputBorder Questions Bold' onchange='ColorFed()' style='width:100%' TabIndex='38' />")
					    %>
                        </td>
					    <td width='1%' class="BorderBottom">
				        <%				            
				            If intmode > 0 Then
				                Response.Write("<img style='CURSOR: pointer' onclick='javascript:OpenHelp(" & Chr(34) & "252" & Chr(34) & ", " & Chr(34) & "txtColor" & Chr(34) & ", " & Chr(34) & "hdColorID" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelpColor' TabIndex='95' />")
				            End If
				            Response.Write("<input type='hidden' id='hdColorID' name='hdColorID' value='" & strColorID & "' />")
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
				    
    				<% If cboTeam.Items.Count > 0 And cboCustomer.Items.Count > 0 Then%>
    				<%
    				    dim strBtnValue as String 
    				    strBtnValue = "Generate " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")
    				%>
				        <tr>
				            <td colspan="5" align="center" nowrap>&nbsp;
						        <input type="submit" name="btnSubmit" id="btnSubmit" value = 'Generate Sample Request' runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 360px; HEIGHT: 20px" TabIndex='45' />
					        </td>
				        </tr>
    				<%End if %>
				<%End if %>
            <%End if %>
       
       <%if CommonFxn.User.ContactType = 2 then  %>
                <% If blnShowVendor Then%>
				    <tr>
    				    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<a id="A5" class="AncHomePage" >Vendor</a>&nbsp;
					        </td>
					        <td colspan="2" class="BorderBottom">
					        <%
				    Response.Write("<a class=questions href=javascript:callProfile(2,'" & strVendorID & "')><input id='hdVendor' name='hdVendor' type='text' value='" & Replace(strVendorName, "'", "&#39;") & "' readonly class='InputNoBorder' style='width:100%' TabIndex='68' /></a>")
				    Response.Write("<input type='hidden' id='hdVendorID' name='hdVendorID' value='" & strVendorID & "' />")
					        %>    
					        </td>
					        <td colspan="2" class="BorderRight BorderBottom">
				            &nbsp;
					        </td >				    
				    </tr>
                <% End If %>
				    <tr>				
					    <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;Customer&nbsp;</td>
					    <td width='40%' class="BorderRight BorderBottom" width="25%">
						    <asp:DropDownList id="cboCustomer_2" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="16" onchange='javascript:FillDepts(this.value)'></asp:Dropdownlist>
					    </td>
					    
					    <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="25%" align="left">&nbsp;Department&nbsp;</td>
					    <td width='40%' colspan="2" class="BorderRight BorderBottom" width="25%">
						    <asp:DropDownList id="cboDept_2" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="16" onchange='javascript:changeCboDept_2(this.value)' ></asp:Dropdownlist>
					    </td>
                    </tr>	
				
				
				
                    <tr>
				
        			<td width='10%' class="BorderLeft BorderRight BorderBottom" width="2%" nowrap align="left">&nbsp;MR Team&nbsp;
					</td>
					<td width='90%' colspan="4" class="BorderRight BorderBottom">
						<asp:DropDownList id="cboMRTeam_2" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="11" onchange='javascript:FillTeams(this.value)' ></asp:DropDownList>
					</td>			
				    </tr>
				 	<tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;Team&nbsp;
					    </td>
					    <td colspan="4" class="BorderRight BorderBottom">
						    <asp:dropdownlist id="cboTeam_2" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="12"  ></asp:Dropdownlist>
					    </td >	
				    </tr>

                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;Product&nbsp;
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
				            If intMode <> 0 Then
				                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "779" & Chr(34) & ", " & Chr(34) & "hdProduct2" & Chr(34) & ", " & Chr(34) & "hdProductID" & Chr(34) & ")' alt='Select Product' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
				            End If
					    %>
					    </td >	
				    </tr>
                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<%=strItemRefCaption%>&nbsp;</td>
					    <td colspan="2" class="BorderBottom">
					    <%
					        Response.Write("<input type='text' id='hdItemRef' name='hdItemRef' value='" & Replace(strItemRef, "'", "&#39;") & "' class='InputNoBorder' onchange='LoadItemDetails(1)' style='width:100%' TabIndex='31' />")
					        Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='" & strItemID & "' />")
					        Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px' onfocus='ItemSelected()' TabIndex='73' />")
					    %>    
					    </td>
					    <td width='1%' class="BorderBottom">
				        <%
				            If intMode > 0 Then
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
					            Response.Write("<textarea id='txtItemDescr' onclick='javascript:CallForms(61)' name='txtItemDescr' rows='4' cols='108' class='inputNoBorder' style='width:100%; cursor: pointer' onblur='javascript:CheckTextAreaLength(this,255)' " & IIf(intmode = 0, " readOnly ", "") & " TabIndex='35'>" & Replace(Replace(Replace(strItemDescr, "'", "&#39;"), Chr(10), ""), Chr(13), "") & "</textarea>")
					        %>
					        
					    </td>
				    </tr>
                    <tr id="trColor">
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;Color&nbsp;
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
					    <td class="BorderRight BorderBottom ErrorMessage" id='td2'>&nbsp;</td>	
				    </tr>

		            <tr id="trSize">
			            <td class="BorderLeft BorderTop BorderRight BorderBottom" width="2%" valign="middle">&nbsp;Size Group&nbsp;
			            </td>
			            <td colspan="3" class="BorderTop BorderBottom">
			                <asp:dropdownlist id='cboSizeString_2' runat='server' height='22' width='100%' Font-Size='X-Small'  TabIndex='39' />
			            </td>
			            <td class="BorderRight BorderTop BorderBottom ErrorMessage">&nbsp;</td>	
		            </tr>	    

				    <tr><td colspan="5" class="FourPX" nowrap>&nbsp;</td></tr>
				    
    				<%
    				    dim strBtnValue as String 
    				    strBtnValue = "Generate " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")
    				%>
				        <tr>
				            <td colspan="5" align="center" nowrap>&nbsp;
						        <input type="submit" name="btnSubmit" id="btnSubmit_2" value = 'Generate Sample Request' runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 360px; HEIGHT: 20px" TabIndex='45' onclick='return ValidateEntry()'   />
					        </td>
				        </tr>
            <%End if %>
            <%If CommonFxn.User.ContactType = 1 Then%>
				<tr>
    				<td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;Customer&nbsp;
					    </td>
					    <td colspan="2" class="BorderBottom">
					    <%
					        Response.Write("<a class=questions href=javascript:callProfile(1,'" & strCustomerID & "')><input id='hdCustomer' name='hdCustomer' type='text' value='" & Replace(strCustomerName, "'", "&#39;") & "' readonly class='InputNoBorder' style='width:100%' TabIndex='68' /></a>")
					        Response.Write("<input type='hidden' id='hdCustomerID' name='hdCustomerID' value='" & strCustomerID & "' />")
					    %>    
					    </td>
					    <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="25%" align="left">&nbsp;Department&nbsp;</td>
					    <td width='40%' colspan="2" class="BorderRight BorderBottom" width="25%">
						    <asp:DropDownList id="cboDept_1" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="16" onchange='javascript:changeCboDept_1(this.value)' ></asp:Dropdownlist>
					    </td>
					    </td >				    
				</tr>
                     <% If blnShowVendor Then%>
				            <tr>				
					            <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;Vendor&nbsp;</td>
					            <td width='40%' colspan=4 class="BorderRight BorderBottom" width="25%">
						            <asp:DropDownList id="cboVendor_1" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="16" ></asp:Dropdownlist>
					            </td>					    
                            </tr>
                    <% End If %>
				
				
				
                    <tr>
				
        			<td width='10%' class="BorderLeft BorderRight BorderBottom" width="2%" nowrap align="left">&nbsp;MR Team&nbsp;
					</td>
					<td width='90%' colspan="4" class="BorderRight BorderBottom">
						<asp:DropDownList id="cboMR_1" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="11" onchange='javascript:FillTeams(this.value)' ></asp:DropDownList>
					</td>			
				    </tr>
				 	<tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;Team&nbsp;
					    </td>
					    <td colspan="4" class="BorderRight BorderBottom">
						    <asp:dropdownlist id="cboMRTeam_1" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="12"  ></asp:Dropdownlist>
					    </td >	
				    </tr>

                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;Product&nbsp;
					    </td>
					    <td colspan="2" class="BorderBottom">
					    <%
					        Response.Write("<input type='text' id='hdProduct' name='hdProduct' value='" & Replace(strProdName, "'", "&#39;") & "' readonly class='InputNoBorder' style='width:100%' TabIndex='71' />")
					        Response.Write("<input type='hidden' id='hdProductID' name='hdProductID' value='" & strProdID & "' />")
					        Response.Write("<input type='text' id='hdProduct2' name='hdProduct2' value='' style='width:0px; height: 0px' onfocus='ProductSelected()' TabIndex='72' />")
					        Response.Write("<input type='hidden' id='hdItemColor' name='hdItemColor' value='" & intIsColor & "' />")
				            Response.Write("<input type='hidden'  id='hdItemSize' name='hdItemSize' value='" & intIsSize & "' />")
					    %>    
					    </td>
					    <td colspan="2" class="BorderRight BorderBottom">
				        <%
				            If intMode <> 0 Then
				                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "779" & Chr(34) & ", " & Chr(34) & "hdProduct2" & Chr(34) & ", " & Chr(34) & "hdProductID" & Chr(34) & ")' alt='Select Product' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
				            End If
					    %>
					    </td >	
				    </tr>
                    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;<%=strItemRefCaption%>&nbsp;</td>
					    <td colspan="2" class="BorderBottom">
					    <%
					        Response.Write("<input type='text' id='hdItemRef' name='hdItemRef' value='" & Replace(strItemRef, "'", "&#39;") & "' class='InputNoBorder' onchange='LoadItemDetails(1)' style='width:100%' TabIndex='31' />")
					        Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='" & strItemID & "' />")
					        Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px' onfocus='ItemSelected()' TabIndex='73' />")
					    %>    
					    </td>
					    <td width='1%' class="BorderBottom">
				        <%
				            If intMode > 0 Then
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
					            Response.Write("<textarea id='txtItemDescr' onclick='javascript:CallForms(61)' name='txtItemDescr' rows='4' cols='108' class='inputNoBorder' style='width:100%; cursor: pointer' onblur='javascript:CheckTextAreaLength(this,255)' " & IIf(intmode = 0, " readOnly ", "") & " TabIndex='35'>" & Replace(Replace(Replace(strItemDescr, "'", "&#39;"), Chr(10), ""), Chr(13), "") & "</textarea>")
					        %>
					        
					    </td>
				    </tr>
                    <tr id="trColor">
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" valign="middle">&nbsp;Color&nbsp;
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
					    <td class="BorderRight BorderBottom ErrorMessage" id='td3'>&nbsp;</td>	
				    </tr>

		            <tr id="trSize">
			            <td class="BorderLeft BorderTop BorderRight BorderBottom" width="2%" valign="middle">&nbsp;Size Group&nbsp;
			            </td>
			            <td colspan="3" class="BorderTop BorderBottom">
			                <asp:dropdownlist id='Dropdownlist5' runat='server' height='22' width='100%' Font-Size='X-Small'  TabIndex='39' />
			            </td>
			            <td class="BorderRight BorderTop BorderBottom ErrorMessage">&nbsp;</td>	
		            </tr>	    

				    <tr><td colspan="5" class="FourPX" nowrap>&nbsp;</td></tr>
				    
    				<%
    				    dim strBtnValue as String 
    				    strBtnValue = "Generate " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")
    				%>
				        <tr>
				            <td colspan="5" align="center" nowrap>&nbsp;
						        <input type="submit" name="btnSubmit" id="btnSubmit_1" value = 'Generate Sample Request' runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 360px; HEIGHT: 20px" TabIndex='45' onclick='return ValidateEntry()'   />
					        </td>
				        </tr>
            <%End if %>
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
