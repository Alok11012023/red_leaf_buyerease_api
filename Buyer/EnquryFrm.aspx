<%@ Page Language="VB" AutoEventWireup="false" CodeFile="EnquryFrm.aspx.vb" Inherits="BuyerEaseBH.EnquryFrm" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html  xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSampleInvoice" runat="server" >  
<link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
<link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />      
    	<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
    <script src="../JQuery/jquery-1.11.2.js" type="text/javascript"></script>
    <script src="../JQuery/CommonJQuery.js" type="text/javascript"></script>

<script language="javascript" type="text/javascript">

    function Clearbuyer() {
        var BuyerID = document.getElementById("hdBuyerID");
        var Nature = document.getElementById("hdBNature");
        var FName = document.getElementById("txtFirstName");
        var LName = document.getElementById("txtlastName");
        var Emailtxt = document.getElementById("textEmailID");
        // var Password = document.getElementById("txtPassword");
        var CmpName = document.getElementById("txtCmpName");
        var ContactNo = document.getElementById("txtContactNo");
        var Address = document.getElementById("txtCmpAddress");
        var Subject = document.getElementById("txtSubject");
        var Body = document.getElementById("txtBody");
        var JobPosition = document.getElementById("txtJobPosition");
        var State = document.getElementById("txtState");
        var City = document.getElementById("txtCity");
        var Zip = document.getElementById("txtZip");
        var Profile = document.getElementById("txtProfile");
        var Country = document.getElementById("hdCountry");
        var Industry = document.getElementById("hdIndustry");
        var BNature = document.getElementById('<%=cboBNature.ClientID%>');
        var Industry = document.getElementById('<%=cboIndustry.ClientID%>');
        var Country = document.getElementById('<%=cboCountry.ClientID%>');
        var EnqSource = document.getElementById('<%=cboEnqSource.ClientID%>');

        Emailtxt.value = ''; Emailtxt.disabled = false;
        BuyerID.value = '';
        FName.value = ''; LName.value = '';
        JobPosition.value = ''; State.value = '';
        City.value = ''; Zip.value = '';
        Profile.value = '';
        //Password.value = ''; 
        CmpName.value = '';
        ContactNo.value = ''; Address.value = '';
        Subject.value = ''; Body.value = '';
        Password.disabled = false;
        Industry.disabled = false; Country.disabled = false; BNature.disabled = false;
        Country.value = ""; BNature.value = "";
        Industry.value = "";

    }

    function Customer_HelpSelected() {
        alert("Vivek");
        var RtnArr = new Array();
        var CustomerID = document.getElementById("hdCustomerID");
        alert("CustomerID :" + CustomerID);
        var value = EnquryFrm.ValidateCustomerID(CustomerID.value, 1).value;
        alert("CustomerID.value : " + CustomerID.value);
        alert(value);
        if (value != '') {

            var CustomerID = document.getElementById("hdCustomerID");
            var Nature = document.getElementById("hdBNature");
            var FName = document.getElementById("txtFirstName");
            var LName = document.getElementById("txtlastName");
            var Emailtxt = document.getElementById("textEmailID");
            //  var Password = document.getElementById("txtPassword");
            var CmpName = document.getElementById("txtCmpName");
            var ContactNo = document.getElementById("txtContactNo");
            var Address = document.getElementById("txtCmpAddress");
            var Subject = document.getElementById("txtSubject");
            var Body = document.getElementById("txtBody");
            var JobPosition = document.getElementById("txtJobPosition");
            var State = document.getElementById("txtState");
            var City = document.getElementById("txtCity");
            var Zip = document.getElementById("txtZip");
            var Profile = document.getElementById("txtProfile");
            var Country = document.getElementById("hdCountry");
            var Industry = document.getElementById("hdIndustry");
            var BNature = document.getElementById('<%=cboBNature.ClientID%>');
            var Industry = document.getElementById('<%=cboIndustry.ClientID%>');
            var Country = document.getElementById('<%=cboCountry.ClientID%>');
            var EnqSource = document.getElementById('<%=cboEnqSource.ClientID%>');
            RtnArr = value.split("|");

            if (RtnArr.length > 8) {
                CustomerID.value = RtnArr[0];
                Emailtxt.value = RtnArr[1];
                FName.value = "";
                Country.value = RtnArr[3];
                alert(RtnArr[3]);
                ContactNo.value = RtnArr[4];
                State.value = RtnArr[5];
                City.value = RtnArr[6];
                Zip.value = RtnArr[7];
                Address.value = RtnArr[8];

                 LName.value = "";
                JobPosition.value = ""; 
                 
                Profile.value = "";
                //Password.value = RtnArr[4]; 
                CmpName.value = "";
                 
                Subject.value = ""; Body.value = "";
                // Password.disabled = true;
                Emailtxt.disabled = true;
                txtFirstName.disabled = true;
                txtlastName.disabled = true;
                txtJobPosition.disabled = true;
                txtCmpName.disabled = true;
                Industry.value = "";
                Industry.disabled = true;
                BNature.value = ""; BNature.disabled = true;
            }
            else {
                Emailtxt.value = ''; Emailtxt.disabled = false;
                CustomerID.value = '';
                FName.value = ''; LName.value = '';
                JobPosition.value = ''; State.value = '';
                City.value = ''; Zip.value = '';
                Profile.value = '';
                //  Password.value = '';
                CmpName.value = '';
                ContactNo.value = ''; Address.value = '';
                Subject.value = ''; Body.value = '';
                // Password.disabled = false;
                Industry.disabled = false; Country.disabled = false; BNature.disabled = false;
            }

        }
    }

    function Buyer_HelpSelected() {
        var RtnArr = new Array();
        var BuyerID = document.getElementById("hdBuyerID");
        alert(BuyerID);
        var value = EnquryFrm.ValidateEmailID(BuyerID.value, 1).value;
        alert(BuyerID.value);
        alert("Value :"+value);
        if (value != '') {

            var BuyerID = document.getElementById("hdBuyerID");
            var Nature = document.getElementById("hdBNature");
            var FName = document.getElementById("txtFirstName");
            var LName = document.getElementById("txtlastName");
            var Emailtxt = document.getElementById("textEmailID");
            //  var Password = document.getElementById("txtPassword");
            var CmpName = document.getElementById("txtCmpName");
            var ContactNo = document.getElementById("txtContactNo");
            var Address = document.getElementById("txtCmpAddress");
            var Subject = document.getElementById("txtSubject");
            var Body = document.getElementById("txtBody");
            var JobPosition = document.getElementById("txtJobPosition");
            var State = document.getElementById("txtState");
            var City = document.getElementById("txtCity");
            var Zip = document.getElementById("txtZip");
            var Profile = document.getElementById("txtProfile");
            var Country = document.getElementById("hdCountry");
            var Industry = document.getElementById("hdIndustry");
            var BNature = document.getElementById('<%=cboBNature.ClientID%>');
            var Industry = document.getElementById('<%=cboIndustry.ClientID%>');
            var Country = document.getElementById('<%=cboCountry.ClientID%>');
            var EnqSource = document.getElementById('<%=cboEnqSource.ClientID%>');
            RtnArr = value.split("|");

            if (RtnArr.length > 19) {
                Emailtxt.value = RtnArr[3];
                BuyerID.value = RtnArr[0];
                FName.value = RtnArr[1]; LName.value = RtnArr[2];
                JobPosition.value = RtnArr[5]; State.value = RtnArr[9];
                City.value = RtnArr[10]; Zip.value = RtnArr[11];
                Profile.value = RtnArr[15];
                //Password.value = RtnArr[4]; 
                CmpName.value = RtnArr[6];
                ContactNo.value = RtnArr[8]; Address.value = RtnArr[12];
                Subject.value = RtnArr[16]; Body.value = RtnArr[17];
                // Password.disabled = true;
                Emailtxt.disabled = true;
                Country.value = RtnArr[7]; Country.disabled = true;
                Industry.value = RtnArr[13];
                Industry.disabled = true;
                BNature.value = RtnArr[14]; BNature.disabled = true;
            }
            else {
                Emailtxt.value = ''; Emailtxt.disabled = false;
                BuyerID.value = '';
                FName.value = ''; LName.value = '';
                JobPosition.value = ''; State.value = '';
                City.value = ''; Zip.value = '';
                Profile.value = '';
                //  Password.value = '';
                CmpName.value = '';
                ContactNo.value = ''; Address.value = '';
                Subject.value = ''; Body.value = '';
                // Password.disabled = false;
                Industry.disabled = false; Country.disabled = false; BNature.disabled = false;
            }

        }
    }





    function BuyerExists(OpenMode) {

        var Email = document.getElementById("textEmailID").value;
        if (Email != '') {

            var BuyerID = document.getElementById("hdBuyerID");
            var Nature = document.getElementById("hdBNature");
            var FName = document.getElementById("txtFirstName");
            var LName = document.getElementById("txtlastName");
            var Emailtxt = document.getElementById("textEmailID");
            //var Password = document.getElementById("txtPassword");
            var CmpName = document.getElementById("txtCmpName");
            var ContactNo = document.getElementById("txtContactNo");
            var Address = document.getElementById("txtCmpAddress");
            var Subject = document.getElementById("txtSubject");
            var Body = document.getElementById("txtBody");
            var JobPosition = document.getElementById("txtJobPosition");
            var State = document.getElementById("txtState");
            var City = document.getElementById("txtCity");
            var Zip = document.getElementById("txtZip");
            var Profile = document.getElementById("txtProfile");
            var Country = document.getElementById("hdCountry");
            var Industry = document.getElementById("hdIndustry");
            var BNature = document.getElementById('<%=cboBNature.ClientID%>');
            var Industry = document.getElementById('<%=cboIndustry.ClientID%>');
            var Country = document.getElementById('<%=cboCountry.ClientID%>');
            var EnqSource = document.getElementById('<%=cboEnqSource.ClientID%>');

            if (EmailValidation()) {
                var RtnArr = new Array();
                if (OpenMode == 4) {


                    var value = EnquryFrm.ValidateEmailID(Email, 0).value;
                    RtnArr = value.split("|");

                    if (RtnArr.length > 19) {
                        BuyerID.value = RtnArr[0];
                        FName.value = RtnArr[1]; LName.value = RtnArr[2];
                        JobPosition.value = RtnArr[5]; State.value = RtnArr[9];
                        City.value = RtnArr[10]; Zip.value = RtnArr[11];
                        Profile.value = RtnArr[15];
                        //Password.value = RtnArr[4];
                        CmpName.value = RtnArr[6];
                        ContactNo.value = RtnArr[8]; Address.value = RtnArr[12];
                        Subject.value = RtnArr[16]; Body.value = RtnArr[17];
                        //  Password.disabled = true;
                        Country.value = RtnArr[7]; Country.disabled = true;
                        Industry.value = RtnArr[13];
                        Industry.disabled = true;
                        BNature.value = RtnArr[14]; BNature.disabled = true; Emailtxt.disabled = false;
                    }
                    else {
                        BuyerID.value = '';
                        FName.value = ''; LName.value = '';
                        JobPosition.value = ''; State.value = '';
                        City.value = ''; Zip.value = '';
                        Profile.value = '';
                        //Password.value = ''; CmpName.value = '';
                        ContactNo.value = ''; Address.value = '';
                        Subject.value = ''; Body.value = '';
                        // Password.disabled = false;
                        Industry.disabled = false; Country.disabled = false; BNature.disabled = false; Emailtxt.disabled = false;
                    }
                }
            } //Validation If Close
            else {
                BuyerID.value = '';
                FName.value = ''; LName.value = '';
                JobPosition.value = ''; State.value = '';
                City.value = ''; Zip.value = '';
                Profile.value = '';
                // Password.value = ''; CmpName.value = '';
                ContactNo.value = ''; Address.value = '';
                Subject.value = ''; Body.value = '';
                // Password.disabled = false;
                Industry.disabled = false; Country.disabled = false; BNature.disabled = false; Emailtxt.disabled = false;
            }

        } //Email If Condition Close


    }

    function checkPass() {
        //Store the password field objects into variables ...
        var pass1 = document.getElementById('txtPwd');
        var pass2 = document.getElementById('txtCnfrmPwd');
        if (pass1.value == pass2.value) {
            return true;
        } else {
            alert("Passwords Do Not Match!")
            document.getElementById('txtPwd').value = "";
            document.getElementById('txtCnfrmPwd').value = "";
            document.getElementById('txtPwd').focus()
            return false;
        }
    }
    function EmailValidation() {
        var s, emailRegEx, IsOkay = false;
        emailRegEx = /^([a-zA-Z0-9_\.\-\+])+\@(([a-zA-Z0-9\-])+\.)+([a-zA-Z0-9]{2,4})+$/;

        s = document.getElementById("textEmailID").value;
        IsOkay = s.match(emailRegEx);
        if (IsOkay) {
            return true;
        }
        else {
            alert("Invalid Email Address");
            document.getElementById("textEmailID").value = "";
            return false;
        }
    }

    function SaveValidation() {
        var str = document.getElementById("hdBNature").value
        var Name = document.getElementById("txtFirstName").value;
        var Email = document.getElementById("textEmailID").value;

        var userLoggedIn = '<%=IIf(CommonFxn.User.LoggedIn,"1","0") %>';
        var intMode = "<%=intMode %>";

        //          if (intMode != 4) {
        //              var Password = document.getElementById("txtPassword").value;
        //          }
        var CmpName = document.getElementById("txtCmpName").value;
        var ContactNo = document.getElementById("txtContactNo").value;
        var Address = document.getElementById("txtCmpAddress").value;
        var Subject = document.getElementById("txtSubject").value;
        var Body = document.getElementById("txtBody").value;

        if (Name == "") { alert("Name can't be blank!!"); document.getElementById("txtFirstName").focus(); return false }
        if (Email == "") { alert("Email can't be blank!!"); document.getElementById("textEmailID").focus(); return false }
        //           if (intMode != 4) {
        //               if (Password == "") { alert("Password can't be blank!!"); document.getElementById("txtPassword").focus(); return false } 
        //           }
        if (CmpName == "") { alert("Company Name can't be blank!!"); document.getElementById("txtCmpName").focus(); return false }
        if (userLoggedIn == 1) {
            var EnquirySource = document.getElementById('<%=cboEnqSource.ClientID%>');
            if (EnquirySource.selectedIndex == 0) {
                alert('Please select Enquiry Source');
                EnquirySource.focus();
                return false;
            }
        }
        if (ContactNo == "") { alert("Contact Phone can't be blank!!"); document.getElementById("txtContactNo").focus(); return false }
        if (Address == "") { alert("Adreess can't be blank!!"); document.getElementById("txtCmpAddress").focus(); return false }
        if (Subject == "") { alert("Subject can't be blank!!"); document.getElementById("txtSubject").focus(); return false }
        if (Body == "") { alert("Body can't be blank!!"); document.getElementById("txtBody").focus(); return false }
        return ProductAddItem_Save();
    }
    function jsOpenItemHelp(sHelpID, txtText, txtID, btnID, sSearchOn, iFieldIndex, iSelectionType, sMoreCriteria, iShowCheckBox, sAddONReturnValue) {
        var sURL, sParam = '';
        if (sHelpID == undefined || sHelpID == null) return;
        if (txtText == undefined || txtText == null) txtText = '';
        if (txtID == undefined || txtID == null) txtID = '';
        if (btnID == undefined || btnID == null) btnID = '';
        //if (sSearchOn == undefined || sSearchOn == null) sSearchOn = '';
        if (iFieldIndex == undefined || iFieldIndex == null || parseInt(iFieldIndex) < 0) iFieldIndex = -1;
        if (iSelectionType == undefined || iSelectionType == null || parseInt(iSelectionType) < 1) iSelectionType = 1;
        if (sMoreCriteria == undefined || sMoreCriteria == null) sMoreCriteria = '';
        if (iShowCheckBox == undefined || iShowCheckBox == null) iShowCheckBox = 0;
        if (sAddONReturnValue == undefined || sAddONReturnValue == null) sAddONReturnValue = '';
        sURL = "<%=url %>";
        sSearchOn = "";
        sParam = "HelpNo=" + sHelpID + "&IdField=" + txtID + "&TextField=" + txtText + "&ButtonOnSelction=" + btnID + ""
        + "&TextAlso=T&HelpType=&FieldIndex=" + iFieldIndex + "&SearchOn=" + sSearchOn + "&SelectionType=" + iSelectionType + ""
        + "&MoreCriteria=" + sMoreCriteria + "&ShowCheckBox=" + parseInt(iShowCheckBox) + "&AddONReturnValue=" + sAddONReturnValue + "";

        sURL += '?' + sParam;
        window.open(sURL, "_blank", "toolbar=no, location=no, directories=no, status=no, menubar=no, scrollbars=no, resizable=no, copyhistory=no, left=200,top=200, width=450, height=400", 0);
    }
    function SetComboValueInHD(strid) {
        var sel;
        if (strid == 0) { sel = document.getElementById("cboIndustry"); }
        if (strid == 1) { sel = document.getElementById("cboBNature"); }
        var sv = sel.options[sel.selectedIndex].value;
        if (strid == 0) { SetValueByID('hdIndustry', '', sv); }
        if (strid == 1) { SetValueByID('hdBNature', '', sv); }
    }

    function UpdateValidation() {
        var Name = document.getElementById("txtFirstName").value;
        var Email = document.getElementById("textEmailID").value;
        //   var Password = document.getElementById("txtPassword").value;
        var CmpName = document.getElementById("txtCmpName").value;
        var userLoggedIn = '<%=IIf(CommonFxn.User.LoggedIn,"1","0") %>';
        if (userLoggedIn == 1) {
            var EnquirySource = document.getElementById('<%=cboEnqSource.ClientID%>');
            if (EnquirySource.selectedIndex == 0) {
                alert('Please select Enquiry Source');
                EnquirySource.focus();
                return false;
            }
        }
        var ContactNo = document.getElementById("txtContactNo").value;
        var Address = document.getElementById("txtCmpAddress").value;
        if (Name == "") { alert("Name can't be blank!!"); document.getElementById("txtFirstName").focus(); return false }
        if (Email == "") { alert("Email can't be blank!!"); document.getElementById("textEmailID").focus(); return false }
        //  if (Password == "") { alert("Password can't be blank!!"); document.getElementById("txtPassword").focus(); return false }
        if (CmpName == "") { alert("Company Name can't be blank!!"); document.getElementById("txtCmpName").focus(); return false }
        if (ContactNo == "") { alert("Contact Phone can't be blank!!"); document.getElementById("txtContactNo").focus(); return false }
        if (Address == "") { alert("Adreess can't be blank!!"); document.getElementById("txtCmpAddress").focus(); return false }
        if (Subject == "") { alert("Subject can't be blank!!"); document.getElementById("txtSubject").focus(); return false }
        if (Body == "") { alert("Body can't be blank!!"); document.getElementById("txtBody").focus(); return false }
    }
    function isNumber(evt) {
        evt = (evt) ? evt : window.event;
        var charCode = (evt.which) ? evt.which : evt.keyCode;
        if (charCode > 31 && (charCode < 48 || charCode > 57)) {
            return false;
        }
        return true;
    }
   </script>
     <script type="text/javascript" language="javascript">
		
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
	    			If cboMRTeam.Items.Count > 0 And cboTeam.SelectedValue <> "" Then 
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
				            //alert(BuyArray[i].id_type);
				            document.Form1.cboDept.options[j].value = BuyArray[i].id_type;
				            j++;
						}
					}
				document.Form1.cboDept.disabled = (document.Form1.cboDept.options.length < 2)
				document.Form1.cboDept.style.visibility = ( (document.Form1.cboDept.options.length < 1) ? 'hidden' : '');
               
		    }
    // =================== End - Customer Combo =====================================================================

    
    function OnPOAdvanceYesNo(val){
        SetValueByID('hdPOAdvanceYesNo','',val);
    }

    // =================== Save Validations =========================================================================
	
    // =================== Help & masters ===========================================================================
		
		function CallForms(jNo)
		    {
		       switch (jNo) {
    		        case 1 : 
    		            window.open("../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=01&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		   	        break;
    		        case 2 : 
    		            window.open("../Master/Team/TeamNav.aspx?OptionId=301081000&TeamType=99&pRowID=&Mode=1&Param=","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 3 : 
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 4 : 
				        var jCustID=''
				        if(document.Form1.cboCustomer != null) jCustID = document.Form1.cboCustomer.value;
				            else if( document.Form1.hdCustomerID != null) jCustID = document.Form1.hdCustomerID.value;
				        if(!IsBlank(jCustID))
    		                window.open("../Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID="+jCustID+"&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;
    		        case 5 : 
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
    		        	break;		
    		        case 6 : 
    		            window.open("../Master/AssociateMaster/AssoRight.aspx?GenTypeID=90&OptionID=301087000&AssociateTypeID=&AssoType=&AssoID=&Mode=1&Param=1|","_blank","toolbar=no, status=yes, scrollbars");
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

		function pload()
			{
				<%
				    If intCloseMe = 1 Then
				        Response.Write("parent.location = 'POEntry.aspx?OptionID=" & strOptionID & "&intmode=2&pRowID=" & strpRowID & "';" & vbNewLine)
				        Response.Write("return;" & vbNewLine)
				    End If
				    
				    If cboMRTeam.Items.Count > 0  Then
				        Response.Write("if(document.Form1.cboCustomer != null)" & vbNewLine)
				        Response.Write("Customer(document.Form1.cboCustomer.value);" & vbNewLine)
				        Response.Write("else if( document.Form1.hdCustomerID != null && !IsBlank(document.Form1.hdCustomerID.value))" & vbNewLine)
				        Response.Write("Customer(document.Form1.hdCustomerID.value);" & vbNewLine)
				    End If

	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(560, 440, true);" & vbNewLine)
	                End If
				%>
			}
        </script>
   </head>
   <body onload="pload()" style="margin: 0 0 0 0">
		<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="smRuleList" runat= "server"></asp:ScriptManager>
<table align='center' width='100%' border='0' cellpadding='1' cellspacing='0'>
    <%  FrontObject.GetPageHeader("EnquryFrm", False, False, 2, 1, "Buyer Enquiry", "")%>

<tr>
<td colspan='3' align='center' valign='Top' >
<table id="tblheader" runat="server" ><tr><td nowrap colspan="3" align="left" valign="middle" >

                <asp:Label ID="lblErrorMsg" runat="server" Font-Bold="True" Font-Size="14px"
                    ForeColor="Red"></asp:Label>&nbsp;&nbsp;<span style="font-size:medium"></span>
                    
            </td></tr></table>
            

           
<%
    If Not IsblnSave Then
        
        Response.Write(" <table width='100%'><tr > <td align='center'>")
        Response.Write(" <table width='55%'> ")
        If strBuyerID = "" Then
            If blnFromNormal Then
                Response.Write("<tr><td align='right' valign='middle'><img src='../sysImages/icon_arrow.GIF' /></td> <td nowrap width='1%' align='left' class='TDTEXT'  valign='middle'  style='width: 10%;'><span style=' font-weight:bold;'>Selected Product</span></td><td colspan='2' align='Right' style='background-color:#e2e2e2;'>")
                Response.Write("<input type='hidden' id='hdEnquryID' name='hdEnquryID' value=''/>")
                If isCartCollection < 1 Then
                    Response.Write("<img id='imgRefInvoiceHelp' name='imgRefInvoiceHelp' style='cursor: pointer;'  ")
                    Response.Write("onclick=" + Chr(34) + "javaScript:jsOpenItemHelp('1018','hdItem_AddRowDs','hdItem_AddRowID','btnItemSelected','')" + Chr(34) + "  alt='Select Item.'  src='../sysImages/help.gif'  TabIndex='25' />")
                End If
                Response.Write("  </td></tr>")
                Response.Write(" <tr><td></td>  <td></td> <td colspan='2' valign='top'>  <div style='overflow:auto; height:50px;'> ")
                Response.Write(" <table id='ProductAddItem_Table' name = 'ProductAddItem_Table' cellpadding='2' cellspacing='0' border='0' style='width:100%'></table>")
                Response.Write(" </div> </td></tr> ")
                
                            
            
                Response.Write("  <tr><td align='right' valign='middle'><img src='../sysImages/icon_arrow.GIF' /></td> <td nowrap width='1%' align='left' class='TDTEXT'  valign='Middle'  style='width: 10%;'><span style=' font-weight:bold;'>Contact Details&nbsp;</span>&nbsp;</td>")
                If intMode = 4 Then
                    Response.Write("<td colspan='2' style='height:21px;background-color:#e2e2e2;' align='right'>")
                    Response.Write("")
                    Response.Write("<input id='hdBuyerID' type='hidden' name='hdBuyerID' value='' />")
                    Response.Write("<img id='imgRefInvoiceHelp' name='imgRefInvoiceHelp' style='cursor: pointer;'  ")
                    Response.Write("onclick=" + Chr(34) + "javaScript:Clearbuyer()" + Chr(34) + "  alt='Buyer' Title=''  src='../sysImages/undo.gif'  TabIndex='25' />")
                
                    Response.Write("<img id='imgRefInvoiceHelp' name='imgRefInvoiceHelp' style='cursor: pointer;'  ")
                    Response.Write("onclick=" + Chr(34) + "javaScript:jsOpenItemHelp('1029','','hdBuyerID','btnBuyerSelected','')" + Chr(34) + "  alt='Select Buyer' Title='Select Buyer'  src='../sysImages/help.gif'  TabIndex='25' />")
                
                    Response.Write("")
                    Response.Write("</td></tr>")
                    
                Else
                    Response.Write("   <td colspan='2' style='height:21px;background-color:#e2e2e2;'></td></tr>")
                End If
            End If
            
        End If
       %>
           <% If blnFromMaster Then%>     
				<tr height='26'>
               
					<td  >&nbsp;
                     
						<asp:label id="Label1" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
				</tr>
                <tr>
					<td width='10%' class="BorderLeft BorderRight BorderBottom" width="2%" nowrap align="left">&nbsp;
					    <a href="javascript:CallForms(1)" id="aMRTeam" class="questions">MR Team&nbsp;</a>
					</td>
					<td width='90%' colspan="3" class="BorderRight BorderBottom">
						<asp:dropdownlist id="cboMRTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" AutoPostBack="True" ></asp:dropdownlist>
					    <%
					        If Not cboMRTeam.Visible And cboMRTeam.Items.Count > 0 Then
					            Response.Write("&nbsp;" & cboMRTeam.SelectedItem.Text & "&nbsp;")
					        ElseIf Not cboMRTeam.Visible Then : Response.Write("&nbsp;")
					        End If
					    %>
					</td>			
				</tr>
				<%If cboMRTeam.Items.Count > 0 Then%>
				    <tr>
					    <td class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;
					        <a href="javascript:CallForms(2)" id="aTeam" class="questions">Division&nbsp;</a>
					    </td>
					    <td colspan="3" class="BorderRight BorderBottom">
						    <asp:dropdownlist id="cboTeam" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="41" AutoPostBack="False" ></asp:dropdownlist>
					        <%
					            If Not cboTeam.Visible And cboTeam.Items.Count > 0 Then
					                Response.Write("&nbsp;" & cboTeam.SelectedItem.Text & "&nbsp;")
					            ElseIf Not cboTeam.Visible Then : Response.Write("&nbsp;")
					            End If
					        %>
					    </td>	
				    </tr>
				    <tr>				
					    <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="2%" align="left">&nbsp;
					        <a href="javascript:CallForms(3)" id="aCustomer" class="questions">Customer&nbsp;</a></td>
					    <td width='40%' class="BorderRight BorderBottom" width="25%">
						    <asp:dropdownlist id="cboCustomer" runat="server" Height="22" Width="100%" Font-Size="X-Small" TabIndex="43" onchange='javascript:Customer(this.value)'></asp:dropdownlist>
					        <%
					            If Not cboCustomer.Visible And cboCustomer.Items.Count > 0 Then
					                Response.Write("&nbsp;" & cboCustomer.SelectedItem.Text & "&nbsp;")
					            ElseIf Not cboCustomer.Visible Then : Response.Write("&nbsp;")
					            End If
				                Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & cboCustomer.SelectedValue & "' />")
					        %>
					    </td>
					    <td width='10%' noWrap class="BorderLeft BorderRight BorderBottom" width="25%" align="left">&nbsp;
					        <a href="javascript:CallForms(4)" id="aDept" class="questions" >Department&nbsp;</a></td>
					    <td width='40%' class="BorderRight BorderBottom" width="25%">
						    <%
						        Response.Write("<select id='cboDept' name='cboDept' Font-Size='X-Small' style='WIDTH: 100%; visibility: visible'></select>")
					        %>
					    </td>
                    </tr>	
                  
				    <%End If %>
		
			    <tr><td colspan="4" class="FourPX" nowrap>&nbsp;<br /><br /><br /><br /><br /><br /><br /><br /></td></tr>
			    
                <% End If %>	
		
        
                  <% If blnFromNormal Then%>             
        <%--'------department-----------------------%>
       <% Response.Write(" <tr><td rowspan='15' colspan='2'></td>")
           '-------Email-------
                Response.Write("<td nowrap width='1%' align='left' class='TDTEXT'>")
                Response.Write("<span style='color:Red;'>*</span>&nbsp;Email&nbsp;</td><td style='width:50%;'>")
        
        Response.Write("<input id='textEmailID' name='textEmailID' class='TxtBox1' onchange='javascript:BuyerExists(" & Chr(34) & intMode & Chr(34) & ")'  style='width: 90%;" & IIf(intMode = 3, "background:lightgray;", "") & "' runat='server' type='text' maxlength='50' onblur='BuyerExists();' value='" & Replace(Dtbuyer.Rows(0).Item("Email"), "'", "&#39;") & "'  " & IIf(intMode = 1 Or intMode = 3, "readonly", "") & "  /> </td></tr>")
        
        Response.Write("")
        Response.Write(" <tr><td nowrap width='1%' align='left' class='TDTEXT'><span style='color:Red;'>*</span>&nbsp;Name&nbsp;</td><td style='width:50%;'>")
            Response.Write(" <input id='txtFirstName' name='txtFirstName' class='TxtBox1' style='width: 44%' runat='server' placeholder='First name' type='text' maxlength='25' value='" & Replace(Dtbuyer.Rows(0).Item("FirstName"), "'", "&#39;") & "' " & IIf(intMode = 1, "readonly", "") & "/>")
            Response.Write(" <input id='txtlastName' name='txtlastName' class='TxtBox1' style='width: 44%' runat='server' type='text' maxlength='25'  placeholder='Last name' value='" & Replace(Dtbuyer.Rows(0).Item("LastName"), "'", "&#39;") & "'  " & IIf(intMode = 1, "readonly", "") & " /></td> </tr>")
        'Response.Write(" <tr><td nowrap width='1%' align='left' class='TDTEXT'><span style='color:Red;'>*</span>&nbsp;Email&nbsp;</td><td style='width:50%;'>")
        ' Response.Write("<input id='textEmailID' name='textEmailID' class='TxtBox1' onchange='javascript:BuyerExists(4)'  style='width: 90%;" & IIf(intMode = 3, "background:lightgray;", "") & "' runat='server' type='text' maxlength='50' onblur='EmailValidation();' value='" & Replace(Dtbuyer.Rows(0).Item("Email"), "'", "&#39;") & "'  " & IIf(intMode = 1 Or intMode = 3, "readonly", "") & "  /> </td></tr>")
        
        
        
        
       
        Response.Write(" <tr><td ></td <td ></td >")
    
        
        
        
    Response.Write("<tr> <td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;&nbsp;&nbsp;Job Position&nbsp;</td><td style='width:50%;'>")
    Response.Write("<input id='txtJobPosition' name='txtJobPosition' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='50'  value='" & Replace(Dtbuyer.Rows(0).Item("JobPosition"), "'", "&#39;") & "'  " & IIf(intMode = 1, "readonly", "") & "/>	</td> </tr>")
    Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'><span style='color:Red;'>*</span>&nbsp;Company Name&nbsp;</td><td style='width:50%;'>")
    Response.Write("<input id='txtCmpName' name='txtCmpName' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='100' value='" & Replace(Dtbuyer.Rows(0).Item("CompanyName"), "'", "&#39;") & "'  " & IIf(intMode = 1, "readonly", "") & " /></td></tr>")
    Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>" & IIf(CommonFxn.User.LoggedIn ,"<span style='color:Red;'>*</span>","") & "&nbsp;Enquiry Source&nbsp;</td><td style='width:50%;'>")%>
            <asp:dropdownlist id='cboEnqSource' runat='server' CssClass='TxtBox1'  style='width:91%;'></asp:dropdownlist>
            <% Response.Write("<input type='hidden' name='hdEnqSource' id='hdEnqSource' value='' /></td></tr>")
                Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;&nbsp;&nbsp;Country&nbsp;</td><td style='width:50%;'>")
                %>
      
        <asp:dropdownlist id='cboCountry' runat='server' CssClass='TxtBox1'  style='width:91%;'></asp:dropdownlist>
        <% Response.Write("<input type='hidden' name='hdCountry' id='hdCountry' value='' /></td></tr>")
            Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'><span style='color:Red;'>*</span>&nbsp;Contact Phone&nbsp;</td><td style='width:50%;'>")
            Response.Write("<input id='txtContactNo' name='txtContactNo' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='15' value='" & Replace(Dtbuyer.Rows(0).Item("PhoneNo"), "'", "&#39;") & "'  " & IIf(intMode = 1, "readonly", "") & "/></td> </tr>")
            Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;&nbsp;&nbsp;State&nbsp;</td><td style='width:50%;'>")
            Response.Write("<input id='txtState' name='txtState' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='15' value='" & Replace(Dtbuyer.Rows(0).Item("State"), "'", "&#39;") & "'  " & IIf(intMode = 1, "readonly", "") & "/></td></tr>")
            Response.Write("<tr> <td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;&nbsp;&nbsp;City&nbsp;</td><td style='width:50%;'>")
            Response.Write("<input id='txtCity' name='txtCity' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='15' value='" & Replace(Dtbuyer.Rows(0).Item("City"), "'", "&#39;") & "'  " & IIf(intMode = 1, "readonly", "") & "/></td> </tr>")
            Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;&nbsp;&nbsp;Zip/Postal Code&nbsp;</td><td style='width:50%;'>")
            Response.Write(" <input id='txtZip' name='txtZip' class='TxtBox1'  style='width: 90%' runat='server' onkeypress='return isNumber(event)'  type='text' maxlength='10' value='" & Replace(Dtbuyer.Rows(0).Item("Zip"), "'", "&#39;") & "'  " & IIf(intMode = 1, "readonly", "") & "/></td></tr>")
            Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'><span style='color:Red;'>*</span>&nbsp;Address&nbsp;</td><td style='width:50%;'>")
            Response.Write("<textarea id='txtCmpAddress' name='txtCmpAddress' rows='3' cols='80' class='inputNoBorder' style='width: 89%'   " & IIf(intMode = 1, "readonly", "") & ">" & Replace(Dtbuyer.Rows(0).Item("Address"), "'", "&#39;") & "</textarea></td> </tr>")
            Response.Write("<tr><td  nowrap width='1%' align='left' class='TDTEXT'>&nbsp;&nbsp;&nbsp;Industry&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td><td style='width:50%;'>")
            ' Response.Write(" <select id='cboIndustry' name='cboIndustry' class='TDTEXT' style='width: 91%' onChange='SetComboValueInHD(0)'>")%>
            <asp:dropdownlist id='cboIndustry' runat='server' CssClass='TxtBox1'  style='width:91%;'>
           <asp:ListItem Value="" Text="-- Please Select --"></asp:ListItem>
          <asp:ListItem value='101' Text="Bag, Footwear and Sporting Product"></asp:ListItem>
          <asp:ListItem value='102' Text="Electrical Appliances"></asp:ListItem>
        <asp:ListItem value='103' Text="Electronics and Electrical Product"></asp:ListItem>
        <asp:ListItem value='104' Text="Electronics"></asp:ListItem>
      <asp:ListItem value='105' Text="Food and Beverage"></asp:ListItem>
       <asp:ListItem value='106' Text="Footwear"></asp:ListItem>
       <asp:ListItem value='107' Text="Furniture"></asp:ListItem>
        <asp:ListItem value='108' Text="Apparel and Fashion Accessories"></asp:ListItem>
         <asp:ListItem value='109' Text="General"></asp:ListItem>
    <asp:ListItem value='110' Text="Gifts"></asp:ListItem>
       <asp:ListItem value='111' Text="Handicrafts and Decorative Items"></asp:ListItem>
      <asp:ListItem value='112' Text="Health Care and Medical Product"></asp:ListItem>
        <asp:ListItem value='113' Text="Furniture and Household Product"></asp:ListItem>
       <asp:ListItem value='114' Text="Household Products"></asp:ListItem>
        <asp:ListItem value='115' Text="Jewelry"></asp:ListItem>
      <asp:ListItem value='116' Text="Machinery Equipment"></asp:ListItem>
       <asp:ListItem value='117' Text="Sports Products"></asp:ListItem>
        <asp:ListItem value='118' Text="elecommunication Products"></asp:ListItem>
       <asp:ListItem value='119' Text="Toys"></asp:ListItem>
         <asp:ListItem value='120' Text="Others"></asp:ListItem>
       </asp:dropdownlist>        
      <% Response.Write("<input type='hidden' name='hdIndustry' id='hdIndustry' value='' /></td></tr>")
        Response.Write("<tr> <td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;&nbsp;&nbsp;Business Nature&nbsp;</td><td style='width:50%;'>") 
           ' Response.Write("<select id='cboBNature' name='cboBNature' class='TDTEXT' style='width: 91%' onChange='SetComboValueInHD(1)'>")%>
         <asp:dropdownlist id='cboBNature' runat='server' CssClass='TxtBox1'  style='width:91%;' >
           <asp:ListItem Value="" Text="-- Please Select --"></asp:ListItem>
           <asp:ListItem Value="201" Text="Buying Agent"></asp:ListItem>
            <asp:ListItem Value="202" Text="Buying office"></asp:ListItem>
            <asp:ListItem Value="203" Text="Chain store"></asp:ListItem>
             <asp:ListItem Value="204" Text="Dept. store"></asp:ListItem>
             <asp:ListItem Value="205" Text="Distributor"></asp:ListItem>
              <asp:ListItem Value="206" Text="Dollar store"></asp:ListItem>
              <asp:ListItem Value="207" Text="Hyper store"></asp:ListItem>
              <asp:ListItem Value="208" Text="Importer"></asp:ListItem>
              <asp:ListItem Value="209" Text="Importer/Exporter"></asp:ListItem>
              <asp:ListItem Value="210" Text="Mail order"></asp:ListItem>
              <asp:ListItem Value="212" Text="Trading firm"></asp:ListItem>
               <asp:ListItem Value="213" Text="Wholesales"></asp:ListItem>
           </asp:dropdownlist>
       <% Response.Write(" <input type='hidden' name='hdBNature' id='hdBNature' value='' />	 </td></tr>")
        Response.Write("<tr><td  nowrap width='1%' align='left' class='TDTEXT'>&nbsp;&nbsp;&nbsp;Profile&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td><td style='width:50%;'>")
           Response.Write("  <textarea id='txtProfile' name='txtProfile' rows='3' cols='80' class='inputNoBorder' style='width: 89%'  " & IIf(intMode = 1, "readonly", "") & ">" & Replace(Dtbuyer.Rows(0).Item("Profile"), "'", "&#39;") & "</textarea>	 </td> </tr>")
       End If
       If strBuyerID = "" Then
           Response.Write(" <tr><td align='right' valign='middle'><img src='../sysImages/icon_arrow.GIF' /></td> <td nowrap width='1%' align='left' class='TDTEXT'  valign='middle' style='width: 10%'><span style=' font-weight:bold;'>Inquiry Details</span></td><td colspan='2' style='height:21px;background-color:#e2e2e2;'> </td></tr>")
           Response.Write(" <tr><td rowspan='2' colspan='2'><td nowrap width='1%' align='left' class='TDTEXT'><span style='color:Red;'>*</span>&nbsp;Subject &nbsp;</td><td style='width:50%;'>")
           Response.Write(" <input id='txtSubject' name='txtSubject' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='50'  value='" & Replace(Dtbuyer.Rows(0).Item("Subject"), "'", "&#39;") & "'  " & IIf(intMode = 1, "readonly", "") & "/>	</td></tr>")
           Response.Write(" <tr><td nowrap width='1%' align='left' class='TDTEXT'><span style='color:Red;'>*</span>&nbsp;Message&nbsp;</td><td style='width:50%;'>")
           Response.Write("  <textarea id='txtBody' name='txtBody' rows='3' cols='80' class='inputNoBorder' style='width: 89%' maxlength='400'  " & IIf(intMode = 1, "readonly", "") & ">" & Replace(Dtbuyer.Rows(0).Item("Message"), "'", "&#39;") & "</textarea>	 </td></tr>")
           Response.Write(" </table></td></tr></table>")
        
       End If
       
       
   Else
      
       If Request("txtSubject") = "" Then
           
       Else
           DisplayActivationMsg()
       End If
       
   End If
			%> 

              <table width="100%"  id="tblFooter" runat="server"><tr > <td align="left" style="width:30%;"></td>
            <td  style="width:40%;">
           <table id="savebtn" runat="server"><tr><td nowrap width="1%" align="right"  colspan="4">
            <input name="btnSave" id="btnSave" runat="server" class="Loginbtn" type="submit" value="Save"  onclick="return SaveValidation();" />
            

             <input type="hidden" name="hdItem_AddRowID" id="hdItem_AddRowID" />
             <input type="hidden" name="hdItemDtl" id="hdItemDtl" />
             <input type="text" name="hdItem_AddRowDs" id="hdItem_AddRowDs"  style="height:0px; width:0px;"/>
              <input type="button" id="btnItemSelected" name="btnItemSelected"  class="InputTopButton" style="WIDTH: 0px; HEIGHT: 0px" onclick="Item_HelpSelected()"/>
              <input type="button" id="btnBuyerSelected" name="btnBuyerSelected"  class="InputTopButton" style="WIDTH: 0px; HEIGHT: 0px" onclick="Buyer_HelpSelected()"/>
              <input type="button" id="btnCustomerSelected" name="btnCustomerSelected"  class="InputTopButton" style="WIDTH: 0px; HEIGHT: 0px" onclick="Customer_HelpSelected()"/>
              </td>
         
           </tr>
            </table></td><td align="right" style="width:30%;" rowspan="12"></td></tr></table>
       
            </td>

 </tr>


 <tr>
<td colspan='3' align='center' valign='Top' >
<div style="width:50%; text-align:right;">
 <input name="btnUpdate" id="btnUpdate" runat="server" class="Loginbtn" type="submit" value="Update"  onclick="return UpdateValidation();" />
 </div>
</td>
</tr>

 <tr > <td colspan="3">
<table cellpadding="0" cellspacing="0" width="100%" border="0">
				<tr><td colspan='2' class='NinePx'>&nbsp;</td></tr>
				
                 <%  FrontObject.GetPageFooter("STYLEENTRY", False, False, 1, 1, "", "<font class='XXSmall Italic'>All dates are in dd/MMM/yyyy Format&nbsp;</font>")%>
			</table>
         
            </td>			
				    </tr>
</table>

	</form>
	</body>
</html>

