<%@ Control Language="VB" AutoEventWireup="false" CodeFile="HTMLReport.ascx.vb" Inherits="BuyerEaseBH.UserControl_HTMLReport" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Expander" TagPrefix="c1" %>

<script type="text/javascript" language=javascript>
    // ================ Exceptions ==========================================
    function OpenException(jExceptionType, jExceptionID, jExceptionDescr, jActTypeID, jSubActID, jSubActDs, jExceptionRole) {
        var jValue = '', jSetDefVal = '', jSetText = '';  // + jExceptionID + '|'+ jExceptionRole + '||||'
        if (parseInt(jExceptionType) < 050) {
            switch (jExceptionType) {
                case '045':            // PO Alerts & Exceptions
                    jSetDefVal = '012' + jExceptionType + '||||||||||||||||||||||||||'
			                    + jExceptionRole + '<%=Replace(Space(77)," ","|")%>' + jExceptionID
			                    + '||' + jActTypeID + '~' + jSubActID + '||||';
                    jSetText = '<%=Replace(Space(22)," ","|")%>' + jExceptionDescr + '||' + jSubActDs + '|';
                    break;
                case '047':            // SR Alerts & Exceptions
                    jSetDefVal = '012' + jExceptionType + '||||||||||||||||||||||||||'
			                    + jExceptionRole + '<%=Replace(Space(70)," ","|")%>' + jExceptionID
			                    + '||' + jActTypeID + '~' + jSubActID + '||||';
                    jSetText = '<%=Replace(Space(15)," ","|")%>' + jExceptionDescr + '||' + jSubActDs + '|';
                    break;
                case '048':            // Task to-do
                    jSetDefVal = '012' + jExceptionType + '|||||||||||||||||||||||||' + jExceptionID + '||||||';
                    jSetText = '';
                    break;
              
                default:
                    return;
            }
            jValue = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/DtToHtml.aspx"%>'
				+ '?ParamInfo=012' + jExceptionType + ''
				+ '&OptionID=301016000'
				+ '&MoreCriteria='
				+ '&setDefValue=' + jSetDefVal + ''
				+ '&SetText=' + jSetText + ''
				+ '&SearchID=hdParam&SearchText=hdParamText&SkipSelSetting=1';
            window.open(jValue, "_blank", "");
        }
        else {
            switch (jExceptionID) {
                case '000000001':            // Stock Min Level FG
                    jValue = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/SpecialDtToHTML.aspx"%>'
				+ '?ParamInfo=STK086'
				+ '&OptionID=302086000';
                    break;
                case '000000002':            // Stock Min Level FG
                    jValue = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/SpecialDtToHTML.aspx"%>'
				+ '?ParamInfo=STK088'
				+ '&OptionID=302088000';
                    break;
                case '000000003':            // Stock Min Level FG
                    jValue = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/SpecialDtToHTML.aspx"%>'
				+ '?ParamInfo=STK087'
				+ '&OptionID=302087000';
                    break;
                case '000000004':            // Stock Min Level FG
                    jValue = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/SpecialDtToHTML.aspx"%>'
				+ '?ParamInfo=STK089'
				+ '&OptionID=302089000';
                    break; 
               
               
               
                default:
                    return;
            }
            
            window.open(jValue, "_blank", "");
        }
        }
    // =============== End = Exceptions =====================================

    // ================ OpenReport==========================================
    function OpenReport(jType, jColType,jID,jText,jParam1,JParam2) 
    {
        var jValue = '', jSetDefVal = '', jMore='', jSetText = '';
        var bItem = false,jFromDate='',jToDate='',jArt='0',jSam='0',jOrd='';
       
        switch (jType) 
        {
            case 'ProductWise': //Product Wise
                switch (jColType) {
                    case 'Ds2':  //Sub Category
                        jSetDefVal = 'MISItemMst||||||||||||||||||||||||0|0|||||9|||36|37|0||||||||||||||||||||||||||1|0|0||||||||||||||||||||' + jID + '||||';
                        jSetText = '||' + jText + '||||';
                        jMore = '1';    
                        break;
                    case 'Ds3':  //Product
                        jSetDefVal = 'MISItemMst||||||||||||||||||||||||0|0|||||9|||36|37|38||||||||||||||||||||||||||1|0|0||||||||||||||||||||' + jID + '||||';
                        jSetText = '||' + jText + '||||';
                        jMore = '1';    
                        break;
                    case 'Ds4':  //Item
                        jSetDefVal = '011||||||||||||||||||||||||0|0|0|0|0|0|9|||||||||||||||||||||||||||||||1|0|0||||||||||||||||||||' + jID + '|||||||';
                        jSetText = '||' + jText + '|||||||';
                        jMore = '';    
                        bItem = true;
                        break;
                    default:
                        return;

                }
                break;
            case 'StatusWise':  //Status Wise
                switch (jID) {
                    case 'ART':
                        jArt = 1;
                        break;
                    case 'SAM':
                        jSam = 1;
                        break;
                    case 'ORD':
                        jOrd = "42";
                        jFromDate = jParam1;
                        jToDate = JParam2;
                        break;
                    default:
                        return;
                }
                switch (jColType) {
                    case 'Ds2': //Category
                        jSetDefVal = 'MISItemMst||' + jFromDate + '|' + jToDate + '|||||||||||||||||||||'+jOrd+'|0|||||9|||36|0|0||||||||||||||||||||||||||1|' + jArt + '|' + jSam + '||||||||||||||||||||||||';
                        jSetText = '';
                        break;
                    case 'Ds3':  //Sub Category
                        jSetDefVal = 'MISItemMst||' + jFromDate + '|' + jToDate + '|||||||||||||||||||||' + jOrd + '|0|||||9|||36|37|0||||||||||||||||||||||||||1|' + jArt + '|' + jSam + '||||||||||||||||||||||||';
                        jSetText = '';
                        break;
                    case 'Ds4':  //Product
                        jSetDefVal = 'MISItemMst||' + jFromDate + '|' + jToDate + '|||||||||||||||||||||' + jOrd + '|0|||||9|||36|37|38||||||||||||||||||||||||||1|' + jArt + '|' + jSam + '||||||||||||||||||||||||';
                        jSetText = '';
                        break;
                    case 'Ds5':  //Item
                        jSetDefVal = '011||' + jFromDate + '|' + jToDate + '|||||||||||||||||||||' + jOrd + '|0|0|0|0|0|9|||||||||||||||||||||||||||||||1|' + jArt + '|' + jSam + '|||||||||||||||||||||||||||';
                        jSetText = '';
                        bItem = true;
                        break;
                    default:
                        return;
                }
                break;
        case 'CollectionWise': // Collection Wise            
            switch (jColType) {
                case 'Ds2': //Category
                    jSetDefVal = 'MISItemMst||||||||||||||||||||||||0|0|||||' + jParam1 + '|||36|0|0||||||||||||||||||||||||||1|0|0|||||||||||||||||||||||' + jID + '|';
                    jSetText = '|||||' + jText + '|';
                    jMore = '1';
                    break;
                case 'Ds3':  //Sub Category
                    jSetDefVal = 'MISItemMst||||||||||||||||||||||||0|0|||||' + jParam1 + '|||36|37|0||||||||||||||||||||||||||1|0|0|||||||||||||||||||||||' + jID + '|';
                    jSetText = '|||||' + jText + '|';
                    jMore = '1';
                    break;
                case 'Ds4':  //Product
                    jSetDefVal = 'MISItemMst||||||||||||||||||||||||0|0|||||' + jParam1 + '|||36|37|38||||||||||||||||||||||||||1|0|0|||||||||||||||||||||||' + jID + '|';
                    jSetText = '|||||' + jText + '|';
                    jMore = '1';
                    break;
                case 'Ds5':  //Item
                    jSetDefVal = '011||||||||||||||||||||||||0|0|0|0|0|0|' + jParam1 + '|||||||||||||||||||||||||||||||1|0|0|||||||||||||||||||||||' + jID + '||||';
                    jSetText = '|||||' + jText + '||||';
                    jMore = '';
                    bItem = true;
                    break;                
                default:
                    return;
            }
            break;
        default:
            return;
        }
        strRepID="";
        if (bItem == true) {

            jValue = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/DtToHTML.aspx"%>'
				        + '?ParamInfo=011&OptionID=401037000&setDefValue=' + jSetDefVal + ''
				        + '&SetText=' + jSetText + '&MoreCriteria=' + jMore + ''
				        + '&SkipSelSetting=0&DONOTLoadSelSetting=1';                      
        }
        else
        {
        jValue = '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/Specialdttohtml.aspx"%>'
				+ '?ParamInfo=MISItemMst&OptionID=401043000&MoreCriteria=' 
				+ '&setDefValue=' + jSetDefVal + '&SetText=' + jSetText + ''
				+ '&SkipSelSetting=1&DONOTLoadSelSetting=1';                 
        }            
    window.open(jValue, "_blank", "");          
    }
    // =============== End = OpenReport =====================================

</script>
<c1:C1Expander runat="server" ID="PnlControlID" CssClass="myPanelClass" HeaderSize="30">
<Header>
    <table width="100%"><tr><td align="center" nowrap><b> 
       <asp:Label runat="server" ID="lblCaption"></asp:Label>  
    </b></td></table>

</Header>
<Content>
<asp:Panel runat="server" ID="pnlControl" CssClass="myPanelClass"  ScrollBars="Auto">
<table>
    <tr>
    <td>
                <span runat="server" id="spanContent" ></span>
    </td>
    <td align="right" valign="top">
        <asp:ImageButton runat="server" ID="btnRefresh" ToolTip="Refresh"  OnClick="Refresh_Click" />
    </td>
    </tr>
</table>
</asp:Panel>
</Content>


</c1:C1Expander>




