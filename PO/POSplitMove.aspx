<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.POSplitMove" CodeFile="POSplitMove.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPOSplitMove" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat="server">
    <script language="javascript">  
/*
	<%
		Response.Write(CommonFxn.ErrObj.ErrorMessage)
	%>
*/
    // ===== Save Data ===============================================================================================
	function callSubmit()
		{
		    var jError=0;

            if( getNumeric(document.Form1.txtTgtOrderQty.value) < 1)
                {
                    jError=1;
                    alert("Please specify the quantity to <%=IIf(Trim(strTargetPOID) = "", "Split", "Move") %>?");
                    return;
                }

            if( getNumeric(document.Form1.txtSrcOrderQty.value) < <%=IIf(Trim(strTargetPOID) = "", 1, 0)%>)
                {
                    jError=1;
                    alert((document.Form1.txtOrderQty - <%=IIf(Trim(strTargetPOID) = "", 1, 0)%>) + " unit(s) can be <%=IIf(Trim(strTargetPOID) = "", "Splitted", "Moved") %> at the max");
                    return;
                }

	        if(!SaveShipToWiseQty()) return;
	        if(!SaveSizeWiseQty()) return;

			document.Form1.btnUpdate.click();
			return true;
		}

	function SaveShipToWiseQty()
		{
		    var i, jShipToWiseQtyStr='', jFldSep='!~|';
	        // ----- Build Ship To wise Qty String --------------------------------------------------
                if(document.Form1.hdQtyShipToID == null) return true;
                if(document.Form1.hdQtyShipToID.length == null) {
					        jShipToWiseQtyStr = document.Form1.hdQtyShipToID.value 
			                    + jFldSep + document.Form1.txtSrcShipToOrderQty.value 
			                    + jFldSep + document.Form1.txtTgtShipToOrderQty.value;
                        }
                    else
                        {
                            for(i=0;i<document.Form1.hdQtyShipToID.length;i++) {
							        jShipToWiseQtyStr += ((IsBlank(jShipToWiseQtyStr)) ? '' : '|~!') 
					                    + document.Form1.hdQtyShipToID[i].value 
					                    + jFldSep + document.Form1.txtSrcShipToOrderQty[i].value 
					                    + jFldSep + document.Form1.txtTgtShipToOrderQty[i].value;
                                }
                        }
	        // --------------------------------------------------------------------------------------
            document.Form1.hdSaveShipToWiseQty.value = jShipToWiseQtyStr;
	        return true;
	    }

	function SaveSizeWiseQty()
		{
		    var i, jSizeWiseQtyStr='', jShipToSizeWiseQtyStr='', jStr, jFldSep='!~|';
	        // ----- Build Size wise Qty String -----------------------------------------------------
	        <%
                For intSzCol = 0 To dtSrcPOSizes.Rows.Count - 1
                    strSzID = Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeID"))
                    ' --- Size wise ------------------------------
	                Response.Write("jSizeWiseQtyStr += ((IsBlank(jSizeWiseQtyStr)) ? '' : '|~!') + '" & strSzID & "';" & vbNewLine)
	                Response.Write("jSizeWiseQtyStr += jFldSep;" & vbNewLine)
	                Response.Write("if(document.Form1.txtSrcOrderQty" & strSzID & " != null) jSizeWiseQtyStr += document.Form1.txtSrcOrderQty" & strSzID & ".value;" & vbNewLine)
	                Response.Write("jSizeWiseQtyStr += jFldSep;" & vbNewLine)
	                Response.Write("if(document.Form1.txtTgtOrderQty" & strSzID & " != null) jSizeWiseQtyStr += document.Form1.txtTgtOrderQty" & strSzID & ".value;" & vbNewLine)
                    ' --------------------------------------------

                    ' --- Ship to & Size wise --------------------
	                Response.Write("jStr = SaveShipToWiseSizeQty('" & strSzID & "', document.Form1.txtSrcShipToOrderQty" & strSzID & ", document.Form1.txtTgtShipToOrderQty" & strSzID & ");" & vbNewLine)
	                Response.Write("if(!IsBlank(jStr)) jShipToSizeWiseQtyStr += ((IsBlank(jShipToSizeWiseQtyStr)) ? '' : '|~!') + jStr;" & vbNewLine)
                    ' --------------------------------------------
                Next
	        %>
	        // --------------------------------------------------------------------------------------

            document.Form1.hdSaveSizeWiseQty.value = jSizeWiseQtyStr;
            document.Form1.hdSaveShipToSizeWiseQty.value = jShipToSizeWiseQtyStr;
	        return true;
	    }
	function SaveShipToWiseSizeQty(jSzID, objSrcShipToSzQty, objTgtShipToSzQty)
		{
		    var i, str='', jFldSep='!~|';
	        // ----- Build Ship To wise Qty String --------------------------------------------------
                if(document.Form1.hdQtyShipToID == null) return '';
                if(document.Form1.hdQtyShipToID.length == null) {
					        str = document.Form1.hdQtyShipToID.value 
			                    + jFldSep + jSzID 
			                    + jFldSep + objSrcShipToSzQty.value
			                    + jFldSep + objTgtShipToSzQty.value;
                        }
                    else
                        {
                            for(i=0;i<document.Form1.hdQtyShipToID.length;i++) {
							        str += ((IsBlank(str)) ? '' : '|~!')
					                    + document.Form1.hdQtyShipToID[i].value 
					                    + jFldSep + jSzID
					                    + jFldSep + objSrcShipToSzQty[i].value
					                    + jFldSep + objTgtShipToSzQty[i].value;
                                }
                        }
	        // --------------------------------------------------------------------------------------
	        return str;
	    }
    // ===== End - Save Data =========================================================================================

    // ===== Validate Target Quantity ================================================================================
    function checkTargetQty(oQty, oSrcQty, oTgtQty, jMinBal)
        {
            if(oQty == null || oSrcQty == null || oTgtQty == null) return;
            
            oTgtQty.value = getNumeric(oTgtQty.value);
            if(getNumeric(oTgtQty.value) < 0) oTgtQty.value = 0;
            if( getNumeric(oTgtQty.value) > getNumeric(oQty.value) - jMinBal)
                oTgtQty.value = getNumeric(oQty.value) - jMinBal;
            oSrcQty.value = getNumeric(oQty.value) - getNumeric(oTgtQty.value);
        }

    
    function checkTgtOrderQty()
        {
            checkTargetQty(document.Form1.txtOrderQty, document.Form1.txtSrcOrderQty, document.Form1.txtTgtOrderQty, <%=IIf(Trim(strTargetPOID) = "", 1, 0)%>);
        }

    function checkTgtShipToOrderQty(jIdx)
        {
            var i, jSrcQty=0, jTgtQty=0;
            if(document.Form1.txtTgtShipToOrderQty[jIdx] != null) {
                    checkTargetQty(document.Form1.txtShipToOrderQty[jIdx], document.Form1.txtSrcShipToOrderQty[jIdx], document.Form1.txtTgtShipToOrderQty[jIdx], 0);
                    for(i=0;i<document.Form1.txtTgtShipToOrderQty.length;i++) {
                            jSrcQty += getNumeric(document.Form1.txtSrcShipToOrderQty[i].value);
                            jTgtQty += getNumeric(document.Form1.txtTgtShipToOrderQty[i].value);
                        }
                }
            else {
                    checkTargetQty(document.Form1.txtShipToOrderQty, document.Form1.txtSrcShipToOrderQty, document.Form1.txtTgtShipToOrderQty, 0);
                    jSrcQty = getNumeric(document.Form1.txtSrcShipToOrderQty.value);
                    jTgtQty = getNumeric(document.Form1.txtTgtShipToOrderQty.value);
                }
            document.Form1.txtSrcOrderQty.value = jSrcQty;
	        document.Form1.txtTgtOrderQty.value = jTgtQty;
        }

    function checkTgtSizeOrderQty(jSzID)
        {
            var objQty, objSrcQty, objTgtQty;
            objQty = eval('document.Form1.txtOrderQty'+jSzID);
            objSrcQty = eval('document.Form1.txtSrcOrderQty'+jSzID);
            objTgtQty = eval('document.Form1.txtTgtOrderQty'+jSzID);
            checkTargetQty(objQty, objSrcQty, objTgtQty, 0);

	        var jSrcQty=0, jTgtQty=0;
	        <%
                For intSzCol = 0 To dtSrcPOSizes.Rows.Count - 1
                    strFld = "document.Form1.txtSrcOrderQty" & Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeID")) & ""
                    Response.Write("if(" & strFld & " != null)" & vbNewLine)
                        Response.Write("jSrcQty += getNumeric(" & strFld & ".value);" & vbNewLine)

                    strFld = "document.Form1.txtTgtOrderQty" & Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeID")) & ""
                    Response.Write("if(" & strFld & " != null)" & vbNewLine)
                        Response.Write("jTgtQty += getNumeric(" & strFld & ".value);" & vbNewLine)
                Next
	        %>
            document.Form1.txtSrcOrderQty.value = jSrcQty;
	        document.Form1.txtTgtOrderQty.value = jTgtQty;
        }

    function checkTgtShipToSizeOrderQty(jIdx, jSzID)
        {
            var objQty, objSrcQty, objTgtQty, totSrcQty, totTgtQty;
            objQty = eval('document.Form1.txtShipToOrderQty'+jSzID);
            objSrcQty = eval('document.Form1.txtSrcShipToOrderQty'+jSzID);
            objTgtQty = eval('document.Form1.txtTgtShipToOrderQty'+jSzID);

            totSrcQty = eval('document.Form1.txtSrcOrderQty'+jSzID);
            totTgtQty = eval('document.Form1.txtTgtOrderQty'+jSzID);
            
	        var jSrcQty=0, jTgtQty=0;
            if(objQty[jIdx] != null) {
                    checkTargetQty(objQty[jIdx], objSrcQty[jIdx], objTgtQty[jIdx], 0);
                    for(i=0;i<objQty.length;i++) {
                            jSrcQty += getNumeric(objSrcQty[i].value);
                            jTgtQty += getNumeric(objTgtQty[i].value);
                        }
                }
            else {
                    checkTargetQty(objQty, objSrcQty, objTgtQty, 0);
                    jSrcQty = getNumeric(objSrcQty.value);
                    jTgtQty = getNumeric(objTgtQty.value);
                }
            totSrcQty.value = jSrcQty;
            totTgtQty.value = jTgtQty;

	        var jSrcQty=0, jTgtQty=0;
	        <%
                For intSzCol = 0 To dtSrcPOSizes.Rows.Count - 1
                    strFld = "document.Form1.txtSrcShipToOrderQty" & Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeID")) & ""
                    Response.Write("if(" & strFld & " != null) {" & vbNewLine)
                        Response.Write("if(" & strFld & "[jIdx] != null)" & vbNewLine)
                            Response.Write("jSrcQty += getNumeric(" & strFld & "[jIdx].value);" & vbNewLine)
                            Response.Write("else jSrcQty += getNumeric(" & strFld & ".value);" & vbNewLine)
                        Response.Write("}" & vbNewLine)

                    strFld = "document.Form1.txtTgtShipToOrderQty" & Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeID")) & ""
                    Response.Write("if(" & strFld & " != null) {" & vbNewLine)
                        Response.Write("if(" & strFld & "[jIdx] != null)" & vbNewLine)
                            Response.Write("jTgtQty += getNumeric(" & strFld & "[jIdx].value);" & vbNewLine)
                            Response.Write("else jTgtQty += getNumeric(" & strFld & ".value);" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                Next
	        %>
            if(document.Form1.txtShipToOrderQty[jIdx] != null) {
                    document.Form1.txtSrcShipToOrderQty[jIdx].value = jSrcQty;
                    document.Form1.txtTgtShipToOrderQty[jIdx].value = jTgtQty;
                }
                else {
                    document.Form1.txtSrcShipToOrderQty.value = jSrcQty;
                    document.Form1.txtTgtShipToOrderQty.value = jTgtQty;
                }            
            checkTgtSizeOrderQty(jSzID);
            // checkTgtShipToOrderQty(jIdx);
        }
    // ===== End - Validate Target Quantity ==========================================================================

    	function CallForm(jGenID,jRowID, jType, jType2)
			{
				switch (jGenID) {
				    case 'CUS' :     // Customer
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'VEN' :     // Vendor
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'COENTRY' :     // Company
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=90&OptionId=301087000&AssociateTypeID=91&AssoType=91&AssoID="+jRowID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'MR' :     // MR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/subTeamEntry.aspx?OptionId=301081000&TeamType=01&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
				    case 'TEM' :     // Team
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamEntry.aspx?OptionId=301081000&TeamType=05&pRowID="+jRowID+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;
            		case 'LR' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType="+jType+"&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	
                   case 'ITEM' :     // LR
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/ItemMasterNav.aspx?OptionId=301061000&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;		
            		case 'SET':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=" + jRowID + "&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'TNA':
            		        window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/TnA/TnAMaster.aspx?OptionID=301064000&pRowID=" + jRowID + "","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'BPO':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/poentry.aspx?OptionId="+jType+"&Mode=&pRowID="+jRowID+"&Param=","_blank","toolbar=no, status=yes, scrollbars");
            				break;	           	
            		case 'POI':
            				window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PO/POItemEntry.aspx?OptionID="+jType2+"&mode=&POID="+jRowID+"&DtlID="+jType+"&ItemID=");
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
            InitJS('POSPLITMOVE', POSplitMove, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');

            //		    if(document.Form1.txtTgtQty != null ) 
            //		        {
            //		            if(document.Form1.txtSzTgtQty != null)
            //		                    {
            //		                        if(document.Form1.txtSzTgtQty.length != null) document.Form1.txtSzTgtQty[0].focus();
            //		                            else document.Form1.txtSzTgtQty.focus();
            //		                    }
            //		                else document.Form1.txtTgtQty.focus();
            //		        }
		        
				
			if(<%=intCloseMe%> > 0)	
			    {
		            if(window.opener != null && window.opener.document.Form1 !=null) 
		                {
		                    if(window.opener.document.Form1.hdRefresh !=null) 
		                        window.opener.document.Form1.hdRefresh.value = '<%=intCloseMe%>';
		                    window.opener.document.Form1.submit();
		                }
		            if(<%=intCloseMe%> > 1)	CallForm('POI','<%=strTargetPOID%>','<%=strPOSetRowID%>', <%=strOptionID%>);
		                else CallForm('POI','<%=strNewPOID%>','<%=strNewSetRowID%>', <%=strOptionID%>);
	                window.close();
			    }
		}
        </script>
    </div>
		<form id="Form1" method="post" runat="server">
			<%
			    DisplayData()

			    Response.Write("<input type='hidden' name='hdSaveShipToWiseQty' id='hdSaveShipToWiseQty' />")
			    Response.Write("<input type='hidden' name='hdSaveSizeWiseQty' id='hdSaveSizeWiseQty' />")
			    Response.Write("<input type='hidden' name='hdSaveShipToSizeWiseQty' id='hdSaveShipToSizeWiseQty' />")
			%>
			<% If lblErrorMsg.Visible Then %>
			    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			<% End If %>
			<input type="button" name="btnUpdate" id="btnUpdate" value="Update" runat="server" style="Width: 0px; Height: 0px" />

              <%  FrontObject.GetPageFooter("POSplitMove", False, True, 5, 1)%>
		</form>
	</body>
</HTML>
