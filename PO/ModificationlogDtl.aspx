<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.ModificationlogDtl" CodeFile="ModificationlogDtl.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
    <head id="hdrMadeupHelpList" runat="server">
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css" />
		<meta http-equiv="X-UA-Compatible" content="IE=9" />
	</head>
	<body onload="pload()" style="margin: 0 0 0 0">
      <div id="Div1" runat="server">
		<script type="text/javascript" language="javascript">
		function selectme() {
            <%
					response.write("if(window.opener != null && window.opener.document.Form1 != null && window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & " != null)" & vbnewline)
					response.write("{" & vbnewline)
					response.write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=GetValueByID('txtCustomerDescr');" & vbnewline)
					response.write("window.opener.document.Form1." & HelpTextfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=GetValueByID('txtCustomerDescr');" & vbnewline)
                    response.write("window.opener.document.Form1." & HelpIdfield & iif(FieldIndex>-1,"[" & FieldIndex & "]","") & ".value=GetValueByID('txtCustomerDescr');" & vbnewline)
					response.write("}" & vbnewline)
				%>
			window.close();
			}
            
		
	    function callSubmit() {
			    var I ;		
			    var IsAnyChecked = false;
				
			    if (document.Form1.chkname.length == undefined)
				    {
					    if (document.Form1.chkname.checked) 
							    return true;
				    }
				
			    for (I=0;I<document.Form1.chkname.length;I++)
				    {
						    if (document.Form1.chkname(I).checked) 
							    {	
								    return true;
							    }
				    }	
				
			    alert("Select Made-ups to remove");
			    return false;
		    }
		function pload(){
                InitJS('MadeupHelpList', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
			}

			function btnSubmit_onclick() {
			    selectme();
			}



function txtCustomerDescr_onclick() {

}

        </script>
       </div>
		<form id="Form1" method="post" runat="server">
         <asp:ScriptManager ID = "smMadeupHelpList" runat="server"></asp:ScriptManager>
			<table cellspacing="0" cellpadding="0" width="100%" border="0">
				<tr class="GroupHead" style="height:22">
                <td align="left">Change Description</td>
					<td align="right">
						<input id="btnHome" class='InputTopButton' style="WIDTH: 60px; HEIGHT: 22px" onclick="javascript:CloseME()" type="button" value="Exit" name="btnHome" />
					</td>
				</tr>
                <tr><td> <br /></td></tr>
				<tr  style="height:28">
                 
					<td  colspan="2">
						<textarea id="txtCustomerDescr" name="txtCustomerDescr" tabindex="13" rows="6" class="inputNoBorder questext2" style="width: 95%;height: 80px" onblur="javascript:CheckTextAreaLength(this,2000)" onclick="return txtCustomerDescr_onclick()"></textarea>&nbsp;
					</td>
		
				</tr>
                <tr>
                    
                <td align="center" colspan="2">
               
               <input type="button" id="btnSubmit" runat="server" value="OK" name="btnSubmit" class="InputButtonBorder XXSmall" visible="true"  onclick="return btnSubmit_onclick()" />
					</td>
                </tr>
			</table>
			
			<input type="hidden" name='hdItemRowID' id='hdItemRowID'/>
            <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->
		</form>
	</body>
</html>
