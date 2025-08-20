<%@ Page Language="VB" AutoEventWireup="false" CodeFile="NewHelpForm.aspx.vb" Inherits="BuyerEaseBH.Helps_NewHelpForm" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1FormDecorator" TagPrefix="c1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1GridView" TagPrefix="c4" %>



<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml" >
<head id="Head1" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <title id ="HelpCaption" runat ="server" >
    
    </title>
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
    
     <!------------------ JavaScript for Close the parent Window --------------------->
     <script type="text/javascript" language="javascript">
         function CloseParentWindow() {

             window.parent.close();
         }
        
        
        
    </script>
    
    
     
    
</head>
<body>
 <script type="text/javascript">
     function ShowDbClkCellVal(cellValue, cellID) {
        
         var parentWinTextObj = window.opener.document.getElementById('<%Response.Write(ViewState("Helptext").ToString())%>');
         parentWinTextObj.value = cellValue;

         var parentWinIDObj = window.opener.document.getElementById('<%Response.Write(ViewState("hdHelpSelectID").ToString())%>');
         parentWinIDObj.value = cellID;

         if ('<%Response.Write(ViewState("hdButton").ToString())%>' != '') {
             var btntoClick = window.opener.document.getElementById('<%Response.Write(ViewState("hdButton").ToString())%>');
           
             btntoClick.click();
           
         }
         window.close();
         return false;
     }
     function GetCellValue(RowIndex) {
         ShowDbClkCellVal(RowIndex);
     }
     function SetSelected() {
         var xyz = document.getElementsByTagName("input");
         var temp = new Array();
         var strHelpText, strHelpId;
         strHelpText = '';
         strHelpId = '';
         //            alert(xyz);
         //            alert(xyz.length);
         for (intLoop = 0; intLoop < xyz.length; intLoop++) {
             if (xyz[intLoop].type == 'checkbox') {
                 if (xyz[intLoop].checked) {
                     //alert(xyz[intLoop].value);

                     temp = xyz[intLoop].value.split('|');
                     strHelpText = strHelpText + '~' + temp[0];
                     strHelpId = strHelpId + '~' + temp[1];
                 }

             }

         }
         //alert (strHelpText);
         //alert (strHelpId);

         var parentWinTextObj = window.opener.document.getElementById('<%Response.Write(ViewState("Helptext").ToString())%>');
         parentWinTextObj.value = strHelpText;

         var parentWinIDObj = window.opener.document.getElementById('<%Response.Write(ViewState("hdHelpSelectID").ToString())%>');
         parentWinIDObj.value = strHelpId;

         window.parent.close();
         return false;




     }

    </script>
    <form id="form1" runat="server" >
    <div>
    <asp:ScriptManager ID="smHelp" runat ="server" ></asp:ScriptManager>
   <c1:C1FormDecorator runat="server" ID="HelpFormDecorator" VisualStylePath="App_Themes/" UseEmbeddedVisualStyles="false" DecorationZoneID="helpForm" />
    <div id ="helpForm" style="vertical-align: top; text-align: left">
     
     <table align="left"    width ="75%"   >
         <!-- Search Text Box and search Button -->
       <tr>
        <td><asp:TextBox  ID ="txtSearch" runat ="server" Width ="220px" ></asp:TextBox></td>
        <td>
        <table>
        <tr>
        <td><asp:Button ID ="btnSearch" runat ="server" Text ="Search" Width ="75px" 
                onclick="btnSearch_Click" /></td>
        <td>                <asp:Button ID ="btnPrint" runat ="server" Text ="Print" Width ="75px" 
                onclick="btnPrint_Click" />
        </td>
        <td>
                <asp:Button ID ="btnExport" runat ="server" Text ="Export" Width ="75px" 
                onclick="btnExport_Click" />
        </td>
        <td>
                <a href="../Master/Catalog/AddFinishedGoodItems.aspx">Add</a>
                <asp:Button ID ="btnAdd" runat ="server" Text ="Add" Width ="75px" 
                onclick="btnAdd_Click" />
        </td>
        
        </tr>
        
        
        </table>
        
                
                </td>
       </tr>
       
       <tr>
         <td colspan ="2"></td>
       </tr>
       
       <!-- C1Grid to Show Search result -->
       <tr>
        <td colspan ="2">
          <asp:UpdatePanel ID="upHelpForm" runat="server" UpdateMode="Always" >
          <ContentTemplate>
           
            
                <c4:C1GridView ID="gdvHelp" runat="server" UseEmbeddedVisualStyles="true" PageSize ="10" ShowHeader ="true" 
                VisualStyle="ArcticFox" AllowPaging="true" OnPageIndexChanging ="gdvHelp_PageIndexChanging" 
                 AllowColMoving="true" AllowSorting="False" AllowColSizing="true" AutoGenerateColumns="false" Width="100%" ShowFilter="True"  FilterMode=Auto
                 OnFiltering="Filter" EmptyDataText="No data available" OnDataBound="gdvHelp_DataBound" SelectedIndex="0" OnRowDataBound ="gdvHelp_RowDataBound" 
                 OnSorting ="Sorting" 
                 AutoGenerateFilterButton="True">
                    <HeaderStyle HorizontalAlign="Center" />
                    <PagerSettings Position="Bottom" Mode="NextPreviousFirstLast" />
                    <RowHeader Visible="true">
                    </RowHeader>
                    <Columns>
                    
                    
                    </Columns>
                                      
                </c4:C1GridView>
            
         </ContentTemplate>
      </asp:UpdatePanel>
        </td>
       </tr>
       
       <!-- Select and Cancel Button -->
       <tr>
        <td align="right" colspan ="2" >
         <table>
          <tr>
          <td><input type=button ID="btnSelect" name="btnSelect" value ="Select" Width ="75px" 
                  onclick="SetSelected()" />
                  </td>
          <td><asp:Button ID ="btnCancel" name ="btnCancel" runat ="server" Text ="Cancel" Width ="75px" 
                  OnClientClick ="CloseParentWindow()"/></td>
          </tr>
         </table>
        
        </td>
        
        
       </tr>
     </table>
    
    </div>
    </div>
    </form>
</body>
</html>
