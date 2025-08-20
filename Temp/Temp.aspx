<%@ Page Language="VB" AutoEventWireup="false" CodeFile="Temp.aspx.vb" Inherits="BuyerEaseBH.Temp_Temp" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <title></title>
    
   </head> 
<body>
    <form id="form1" runat="server">
    <div>
    <script type="text/javascript" language="javascript">
        function OpenEnclosureHelp(sContextType) {
            var sWhere = " MainID = '" + sContextType + "' ";
            jsOpenHelp("80", "txtEncType", "hdFileType", "btnFileType", sWhere);
        }
    </script>     
        <table>
            <tr>
                <td>
                    <input id='txtEncType' name='txtEncType' value='' />
                </td>
                <td>
                <%                   
                    Response.Write("<img id='imgFileType' name ='imgFileType' style='cursor: pointer;' onclick=" & Chr(34) & "javaScript:OpenEnclosureHelp(11)" & Chr(34) & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' />")
                    %>
                </td>
            </tr>
        </table>
        <input id='Text1' name='Text1' value='' />
    </div>  
   </form>
</body>
</html>
