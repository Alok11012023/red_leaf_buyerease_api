<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.EmployeeDetails"
    CodeFile="AgentCommissionTypeDetails.aspx.vb" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrEmployeeDetails" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <link runat="server" id="Link5" rel="stylesheet" type="text/css" />
    <script type="text/javascript" src="https://cdnjs.cloudflare.com/ajax/libs/bluebird/3.3.5/bluebird.min.js"></script>
    <script type="text/javascript" src="https://ajax.googleapis.com/ajax/libs/jquery/1.9.1/jquery.min.js"></script>
    <script type="text/javascript" src="https://maxcdn.bootstrapcdn.com/bootstrap/3.3.7/js/bootstrap.min.js"></script>
    <script type="text/javascript" src='https://cdn.jsdelivr.net/sweetalert2/6.3.8/sweetalert2.min.js'></script>
    <link media="screen" rel="stylesheet" href='https://cdn.jsdelivr.net/sweetalert2/6.3.8/sweetalert2.min.css' />
    <link media="screen" rel="stylesheet" href='https://cdn.jsdelivr.net/sweetalert2/6.3.8/sweetalert2.css' />
    <script type="text/javascript" language="javascript">
        function SaveMessage() {
            if ($("#BtnSave").val() == "Save") {
                if (confirm("Do you want to save the record !!") == true) {
                    alert(' Agent Commission Saved Success !!')
                    window.location.href = "AgentCommissionTypeNav.aspx";
                } else {
                    return false;
                }
            }

            else if ($("#BtnSave").val() == "Update") {
                if (confirm("Do you want to update the record !!") == true) {
                    alert(' Agent Commission updated Success !!')
                    window.location.href = "AgentCommissionTypeNav.aspx";
                } else {
                    return false;
                }
            }

        }

    </script>
</head>
<body style="margin: 0 0 0 0">
    <div id="Div1" runat="server">
    </div>
    <form id="Form1" method="post" enctype="multipart/form-data" runat="server">
    <asp:ScriptManager ID="scriptmanager1" runat="server">
    </asp:ScriptManager>
    <asp:UpdatePanel ID="updatePanel1" runat="server">
        <ContentTemplate>
            <table style="width: 100%" cellspacing="0" cellpadding="2" border="0">
                <tr class="GroupHead" height="22">
                    <td nowrap="" align="left" colspan="2">
                        <a id="Top">&nbsp;Agent CommissionType Details</a>
                    </td>
                    <td>
                        <asp:Label ID="lblErrorMsg" ForeColor="Red" Font-Size="X-Small" Font-Bold="True"
                            runat="server"></asp:Label>
                    </td>
                    <td nowrap align="right">
                        <input type="button" name="BtnSave" id="BtnSave" runat="server" class="InputButtonBorder XXSmall"
                            onclick="SaveMessage();" style="width: 60px; height: 20px" value="Save" />
                        <input type="button" name="BtnExit" id="BtnExit" runat="server" class="InputButtonBorder XXSmall"
                            onclick='javascript:Close()' style="width: 60px; height: 20px" value="Exit" />
                    </td>
                </tr>
                <tr>
                    <td nowrap class="BorderRight BorderBottom  questext2">
                        &nbsp;Types of Commission Master&nbsp;
                    </td>
                    <td nowrap class="BorderRight BorderBottom">
                        <asp:DropDownList ID="cboAgentCommissionType" runat="server" Height="22" Width="200px"
                            TabIndex="1" valign="Top" CssClass="questext2">
                        </asp:DropDownList>
                    </td>
                </tr>
                <tr>
                    <td nowrap class="BorderRight BorderBottom questext2">
                        &nbsp;Types of Logic&nbsp;
                    </td>
                    <td nowrap style="width: 10%" class="BorderRight BorderBottom">
                        <asp:TextBox ID="txtAgentCommissionDescription" runat="server" TextMode="MultiLine"
                            CssClass="questext2" Width="450px" Height="25px"></asp:TextBox>
                    </td>
                </tr>
                <tr>
                    <td style="width: 1%">
                    </td>
                    <td nowrap style="width: 1%" class="questext2">
                        <asp:CheckBox ID="ActiveCheckBox" runat="server" Style="margin-left: 200px; padding: 9px;
                            border: #e2e2e2 1px solid" Text="Active" Checked />
                    </td>
                </tr>
            </table>
        </ContentTemplate>
        <Triggers>
        </Triggers>
    </asp:UpdatePanel>
    <input id="hdempID" type="hidden" name="hdEmpID" value="<%= strpRowID%>" />
    <input id="HdEmpImgID" type="hidden" name="HdEmpImgID" value="<%= strImgID%>" />
    <input type="hidden" name="hdpRowID" id="hdpRowID" value="<%=strpRowID%>" />
    <input type="hidden" id="hdsave" name="hdsave" value='' />
    <input type="hidden" id="hdErSal" name="hdErSal" value='' />
    <input type="hidden" id="hdDeSal" name="hdDeSal" value='' />
    <input type="hidden" id="hdLeave" name="hdLeave" value='' />
    <div>
    </div>
    </form>
    <script type="text/javascript" language="javascript">
        function Close() {
            window.close();
        }
    </script>
</body>
</html>
