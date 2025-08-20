<%@ Control Language="VB" AutoEventWireup="false" CodeFile="DatePickerControl.ascx.vb" Inherits="BuyerEaseBH.UserControl_DatePickerControl" %>

     <asp:ScriptManager runat="server"  ID="DatePanel"  ></asp:ScriptManager>
     <asp:UpdatePanel ID="UpdatePanel1" runat=server >
    <ContentTemplate>
    
        <asp:Panel ID="Panel1" runat=server BorderStyle=None>
            <table>
                <tr>
                    <td runat=server id="tdcheckBox">
                        
                    </td>
                    <td runat=server id="tdContent">
                    
                    </td>
                </tr>
            
            </table>
        
        </asp:Panel>
    </ContentTemplate>
    </asp:UpdatePanel>

