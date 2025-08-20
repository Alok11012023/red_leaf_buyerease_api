<%@ Page Language="VB" AutoEventWireup="false" Inherits="BuyerEaseBH.SmplEntryCancelReason" CodeFile="SmplEntryCancelReason.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrSmplEntryCancelReason" runat="server">
         <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
    <body style="margin: 0 0 0 0">
    <div runat="server">
    <script type="text/javascript" language="javascript">


        function SetCancelReason(rdObj, hdObj)
            {
                rdObj.checked = true;               
                hdObj.value = rdObj.value;
                document.Form1.txtCancelReason.disabled = ( IsBlank(rdObj.value) ? false : true );
                if(IsBlank(rdObj.value)) document.Form1.txtCancelReason.focus();
            }

        function back()
            {
                 window.close();
            }

        function SubmitCancelReason()
            {
                if(IsBlank(document.Form1.hdCancelReasonID.value) && IsBlank(document.Form1.txtCancelReason.value))
                    {
	                    alert('Please specify Reason of Cancellation!');
	                    document.Form1.txtCancelReason.focus();
	                    return false;
                    }

                    //Lalit     Commented Code Replaced with uncommented
////                 window.returnValue = ''+document.Form1.rdCancelReason.value  
////                    +'|'+ (IsBlank(document.Form1.rdCancelReason.value) ? document.Form1.txtCancelReason.value : '') +'';
                    
                    
                    window.returnValue = ''+document.Form1.hdCancelReasonID.value  
                    +'|'+ (IsBlank(document.Form1.hdCancelReasonID.value) ? document.Form1.txtCancelReason.value : '') +'';
                    
                //---------------------------------------------------------------------------------------------------------
                
                back();
	        }

        </script>
    </div>
		<form id="Form1" method="post" runat="server">   
        <table cellpadding='2' cellspacing='0' border='0' align="center" width="90%">
            <%		
                Dim intLoopCount As Integer
                Response.Write("<tr class='GroupHead' style='height:22'><td colspan='2'>&nbsp;Set Cancellation Reason</td></tr>")

                For intLoopCount = 0 To dtCancelReason.Rows.Count - 1
                    Response.Write("<tr>")
                    Response.Write("<td align='right' valign='top' class='BorderLeft'>")
                    Response.Write("<input type='radio' name='rdCancelReason' id='rdCancelReason' " & IIf(Trim(dtCancelReason.Rows(intLoopCount).Item("pGenRowID")) = Trim(strCancelID), "checked", "") & " value='" & dtCancelReason.Rows(intLoopCount).Item("pGenRowID") & "' onclick='SetCancelReason(this, document.Form1.hdCancelReasonID)' />")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td align='left' valign='top' class='BorderRight Questions'>")
                    ' Response.Write("<a class='Questions' href='javascript:SetCancelReason(document.Form1.rdCancelReason[" & intLoopCount & "], document.Form1.hdCancelReasonID)'>")
                    Response.Write(dtCancelReason.Rows(intLoopCount).Item("MainDescr") & "</a>")
                    If Trim(dtCancelReason.Rows(intLoopCount).Item("pGenRowID")) = "" Then
                        Response.Write("&nbsp;<input id='txtCancelReason' name='txtCancelReason' type='text' maxLength='100' value='" & Replace(Trim(strCancelDs), "'", "&#39;") & "' " & IIf(Trim(strCancelID) = "", "", " disabled ") & " class='InputBorder Questions' style='width:250px' />")
                    End If
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                Next

                          
                Response.Write("<tr><td colspan='2' align='center' class='BorderTop NinePX'>&nbsp;</td></tr>")
                Response.Write("<tr><td colspan='2' align='center'>")
                Response.Write("<input type='button' id='btnOk' name='btnOk' value='Cancel SR' onclick='SubmitCancelReason()' class='InputButtonBorder XXSmall' style='Width: 100px; HEIGHT: 20px'/>&nbsp;")
                Response.Write("<input type='button' id='btnCancel' name='btnCancel' value='Do not Cancel' onclick='back()' class='InputButtonBorder XXSmall' style='Width: 100px; HEIGHT: 20px'/>&nbsp;")
                Response.Write("</td></tr>")
            %> 		                                  
        </table>
        <input type="hidden" id="hdCancelReasonID" name="hdCancelReasonID" value="<%=Trim(strCancelID) %>"/>
    </form>
</body>
</html>
