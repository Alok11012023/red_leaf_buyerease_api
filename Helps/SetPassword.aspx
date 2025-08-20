<%@ Page Language="VB" MasterPageFile="~/Project.master" AutoEventWireup="false" CodeFile="SetPassword.aspx.vb" Inherits="BuyerEaseBH.SetPassword" %>

<asp:Content ID="pageContent" ContentPlaceHolderID="MainContent" Runat="Server">
        <link rel="stylesheet" type="text/css" runat="server" id="cssLink" />
		<meta content="Microsoft Visual Studio.NET 7.0" name="GENERATOR" />
		<meta content="Visual Basic 7.0" name="CODE_LANGUAGE" />
		<meta content="JavaScript" name="vs_defaultClientScript" />
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema" />	

		<%if intSuccess <> 1  then %> 
		    
		    <table align='center' width='400' border='0' cellpadding='3' cellspacing='0'>

            <!-------- Table Header--------------->
           <tr><td colspan='3'>&nbsp;</td></tr>
           <tr style='height: 22px' class='GroupHead'><td colspan='3' align='center'>Change Password</td></tr>

            <!--------  User Name---------------------->
            <tr><td class='GroupBorderLeft'>&nbsp;</td>
            <td class='NormalJutify'>
                <%  
                    If CommonFxn.User.ID <> strUserID Then
                        Response.Write("Set Password for <strong>" & Trim(dtUserDtl.Rows(0).Item("UserName")) & "</strong>")
                    Else
                        Response.Write("You have Login as <strong>" & Trim(CommonFxn.User.Name) & "</strong>")
                    End If
                %>
            </td>
            <td class='GroupBorderRight' style="width: 13px">&nbsp;</td></tr>

            <!--------------------Message-------------------------->
            <!------------------ Change Password--------------------->
            <tr><td class='GroupBorderLeft' style="height: 45px">&nbsp;</td>
            <td class='NormalJutify' style="height: 45px">
            To keep your login totally secure, you are advised to change your password often. 
            You should always keep your password personal to you alone.</td>
            <td class='GroupBorderRight' style="width: 13px; height: 45px;">&nbsp;</td></tr>
            <tr><td align='center' valign='top' colspan='3' class='GroupBorderLeft GroupBorderRight GroupBorderBottom'>
            <!--------------Main Table------------------------------>
                <table align='center' width='350' border='0' cellpadding='4' cellspacing='0'>
                    <!------------------- Show Error Message----------------------------->
                        <%If lblErrorMsg.Visible Then%>
                            <tr><td nowrap align='left' class='Font11px'>&nbsp;</td>
                            <td  align='justify'  class='ErrorMessage'>
                               <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>
                            </td>
                            </tr>
                        <%End If%>
                    <% 
                        If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011") Then
                     %>
                    <!-----------Old Password--------------------------->
                        <tr>
                        <td nowrap align='left' valign='middle' class='questions'>Old Password</td>
                        <td align='left'>
                        <asp:textBox  ID="txtOldPwd" name="txtOldPwd"  TextMode="Password"  MaxLength="50" runat="server" autocomplete="off" CssClass="InputText" TabIndex='1' />
                        <sup class='ErrorMessage'>*</sup>
                        </td>
                        </tr>
                    <% End If%>
                         <!--------------Change Password------------------------>
                        <!----------------New Password------------------------>
                        <tr>
                        <td nowrap align='left' class='questions'>New Password</td>
                        <td align='left'>
                        <asp:textBox  ID="txtNewPwd" name="txtNewPwd" TextMode="Password"  MaxLength ="50" runat="server" autocomplete="off" CssClass="InputText" TabIndex='2' />
                        <sup class='ErrorMessage'>*</sup><br />
                         <ajaxToolkit:PasswordStrength ID="PasswordStrength1" runat="server" TargetControlID="txtNewPwd"
                            DisplayPosition="Belowleft"  
                            StrengthIndicatorType="Text"
                            PreferredPasswordLength="6" 
                            PrefixText="Strength:"
                            TextStrengthDescriptions="Poor;Weak;Average;Strong;Excellent"
                            StrengthStyles="TextIndicator_TextBox1_Strength1;TextIndicator_TextBox1_Strength2;TextIndicator_TextBox1_Strength3;TextIndicator_TextBox1_Strength4;TextIndicator_TextBox1_Strength5"
                            MinimumNumericCharacters="1" MinimumSymbolCharacters="1" RequiresUpperAndLowerCaseCharacters="true" 
                            HelpHandleCssClass="TextIndicator_TextBox3_Handle"
                            HelpHandlePosition="LeftSide"/>	
                        </td>
                        </tr>
                       	<tr><td nowrap class=" FourPX" colspan='7'>&nbsp;</td></tr>

                        <!--------------------Reconfirm Password---------------------------->
                        <tr>
                        <td nowrap align='left' class='questions'>ReConfirm Password</td>
                        <td align='left' >
                        <asp:textBox  ID="txtRePwd" name="txtRePwd" TextMode="Password"  MaxLength="50" runat="server" autocomplete="off" CssClass="InputText" TabIndex='3' />
                        <sup class='ErrorMessage'>*</sup>
                        </td>
                        </tr>
                        <!--------------------Message----------------------------------->
                        <tr><td nowrap align='left'>&nbsp;</td>
                        <td nowrap align='left' colspan='2' class='Font11px'><sup><span class='ErrorMessage'>*</span> designates required fields</sup>
                        </td></tr>

                        <!-------------------Login---------------------------------------->
                        <tr>
                        <td align='left'>&nbsp;</td>
                        <td align='left' colspan='2'>
                        <input name='btnSetMyPwd' id='btnSetMyPwd' class='InputButtonBorder XXSmall' type='submit' value='Change' style='width: 60px' runat="server"  tabindex="4" />
                        <input name='btnCloseME' id='btnCloseME' class='InputButtonBorder XXSmall' type='button' value='Exit' onclick='CloseME()' style='width: 60px' tabindex="5" />
                        </td>
                        </tr>
                </table>
            </td></tr>

            <!----------- General Message ----------------->
            <tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft FourPX'>&nbsp;</td></tr>
           

            <!--------------Change Password-------------->
            <tr><td class='GroupBorderLeft'>&nbsp;</td>
            <td class='questions justify'>
            <a  tabindex="4"  class='AncHomePage' href='javascript:OpenUserEntry()'>Update  Profile</a><br />
            To avail the maximum benefit of the <%=Trim(CommonFxn.SystemValues.Item("ProductName"))%>, you are advised to keep your profile current and updated. 
            You may update your profile by <a  tabindex="4" class='AncHomePage' href='javascript:OpenUserEntry()'>clicking here</a>.
            </td>
            <td class='GroupBorderRight' style="width: 13px">&nbsp;</td></tr>


            <tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft GroupBorderBottom FourPX' style="height: 12px">&nbsp;</td></tr>
            <!---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------->
            </table>

		<% Else %>
            <% ThankYou() %>
		<%End If%>
</asp:Content>
