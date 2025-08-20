<%@ Control Language="VB" AutoEventWireup="false" ClassName = "HelpControl" CodeFile="HelpControl.ascx.vb" Inherits="BuyerEaseBH.UserControl_HelpControl" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1FormDecorator" TagPrefix="c1" %>
<!------------------ Style Sheet --------------------->
 
<!------------------ JavaScript for open the Window --------------------->
 <script type="text/javascript">


     function <%Response.Write(me.ClientID)%>_OpenGenHelp(jPath, _HelpId, txtBoxID, ReturnValueBoxID, hdBtnID) {

         //window.open ("../../Help/HelpForm.aspx?ID=" + _HelpId +"&Helptext=" + txtBoxID + "&ReturnValueBoxID=" +ReturnValueBoxID + ""  , "_blank","width=450, height=360"); 
         window.open(jPath + "?ID=" + _HelpId + "&Helptext=" + txtBoxID + "&ReturnValueBoxID=" + ReturnValueBoxID + "&hdButton=" + hdBtnID + "&SessionID=<%Response.Write(me.ClientID)%>" , "_blank", "width=600, height=450");


     }
     function <%Response.Write(me.ClientID)%>_btnClick() { 
        
        <%Response.Write(OnChangeFxn) %>;
        if(typeof helpUserControlChanged == 'function') 
        { 
            alert('test');
            var txtID = document.getElementById('<%Response.Write(hdHelpSelectID.ClientID)%>');
            var txttext =  document.getElementById('<%Response.Write(txtHelp.ClientID) %>');
            helpUserControlChanged('<%Response.Write(me.ID)%>','<%Response.Write(me.ClientID)%>',txtID.value,txttext.value);
        }
     }
     function <%Response.Write(me.ClientID)%>_ClearControl()
     {
         var txtID = document.getElementById('<%Response.Write(hdHelpSelectID.ClientID)%>');
         var txttext =  document.getElementById('<%Response.Write(txtHelp.ClientID) %>');
         txtID.value='';
         txttext.value='<%Response.Write(DefaultText) %>';
     
     }
     
</script>

<div >
<c1:C1FormDecorator runat="server" ID="HelpControlDecorator" UseEmbeddedVisualStyles="true" VisualStyle="ArcticFox" DecorationZoneID="helpUserControl" />

  <div id ="helpUserControl" >
   <table width="<%Response.Write(Width)%>" border="0" >
             <tr>
               <!-- Help Text Box And Link -->
               <td style="white-space:nowrap" align ="left" >
                <asp:TextBox ID ="txtHelp" runat ="server" EnableViewState ="true" style="height:25px"   ReadOnly="True" Text='ashish'></asp:TextBox>
                <asp:DropDownList ID="ddlHelp" AutoPostBack="true" runat="server" OnSelectedIndexChanged="ddlHelp_SelectedIndexChanged"  EnableViewState = "true"  Font-Size="X-Small" EnableTheming="true"></asp:DropDownList>
               
               </td>
               <asp:HiddenField ID ="hdHelpSelectID" runat ="server" EnableViewState ="true" />
               <input type=button id="<%Response.Write(me.ClientID)%>_btnHelpSelectID" onclick="javascript:<%Response.Write(me.ClientID)%>_btnClick()" style="width: 0px; height: 0px" size="0">
               <%If _UserPreference = 3 Then%>
                   <td align ="left"  > 
                       <img ID ="imgHelp" ToolTip ="Help" src ="<%Response.Write(Me.ResolveClientUrl("~/sysImages/file.gif")) %>" style="height: 16px;" onclick='<%Response.Write(me.ClientID)%>_OpenGenHelp("<%Response.Write(Me.ResolveClientUrl("~/Helps/NewHelpForm.aspx")) %>","<%Response.Write(HelpId.ToString()) %>","<%Response.Write(txtHelp.ClientID) %>","<%Response.Write(hdHelpSelectID.ClientID) %>","<%Response.Write(me.ClientID)%>_btnHelpSelectID")' />
                   </td>
                   <% If DefaultText <> "" Then%>
                   <td align ="left"  > 
                       <img ID ="imgClear" ToolTip ="Reset" src ="<%Response.Write(Me.ResolveClientUrl("~/sysImages/file.gif")) %>" style="height: 16px;" onclick='<%Response.Write(me.ClientID)%>_ClearControl()' />
                   </td>
                   <%End If%>
               <%End If%>
              <td colspan ="2">
                  </td>
             </tr>
        
             
    </table>
  </div> 


</div>
