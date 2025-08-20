<%@ Control Language="VB" AutoEventWireup="false" CodeFile="GraphViewControl.ascx.vb" Inherits="UserControl_GraphViewControl" %>
<div style="margin:5px; border:1px solid #A4D3E3;">
    <div style="text-align:left; height:30px; width:100%; border:1px solid #A4D3E3; background-color:#0089B7;">
        <div style="color:White; font-family:Verdana; height:100%; width:100%; font-size:14px; padding:6px;"><%=Caption %>
            <a style="float:right; margin-right:20px; font-family:Verdana; font-size:10px; color:White;" href="javascript:ConfigRepCS('CS<%=ContentID %>')">Configure</a></div>
    </div>
    <div id="dvGraph" runat="server" style="padding:10px;"></div>
    <input type='button' name='btnReLoadCS' id='btnReLoadCS' value='Re-Load CS' onclick='ReLoadCS()' style='height:0; width:0; visibility:hidden; display:none;'/>
    <input type='hidden' name='hdReLoadCSParam' id='hdReLoadCSParam' value='' />
</div>

<%--<table name="tblGraph" id="tblGraph" style="display: " cellspacing="0" cellpadding="0" width="100%" border="0">
        <tr class="silver" height="20">
            <td nowrap="" width="1%" align="left" valign="middle" class="BorderLeftSilver BorderTopSilver">
                <img style="cursor: pointer; margin-left: 4px; margin-right: 2px;" onclick="ShowCSTree(&quot;CS96&quot;)"
                    alt="" src="/BuyerEaseV2/222/sysImages/minus.gif" title="Collapse" name="exImgCS96"
                    id="exImgCS96">
            </td>
            <td nowrap="" width="95%" colspan="1" align="left" valign="middle" class="BorderTopSilver">
                &nbsp;<a class="AncHomePage" href='javascript:ShowCSTree("CS96")'>Customer PO Growth
                    Comparison</a>&nbsp;
            </td>
            <td nowrap="" id="exCS96" name="exCS96" style="" width="1%" align="left" valign="middle"
                class="BorderLeftWhite BorderTopSilver">
                <img style="cursor: pointer; margin-top: 1px; margin-bottom: 2px; margin-left: 2px;
                    margin-right: 2px;" onclick="LoadCS(&quot;CS96&quot;,0)" alt="" src="/BuyerEaseV2/sysImages/refresh.gif"
                    title="Refresh"><input type="hidden" name="hdLoadedCS96" id="hdLoadedCS96" value="1">
            </td>
            <td nowrap="" id="exCS96" name="exCS96" style="" width="1%" align="left" valign="middle"
                class="BorderLeftWhite BorderTopSilver Bold" title="Configure">
                <img style="cursor: pointer; margin-top: 1px; margin-bottom: 2px; margin-left: 2px;
                    margin-right: 2px;" onclick="ConfigRepCS(&quot;CS96&quot;)" alt="Configure" src="/BuyerEaseV2/sysImages/icon_toolbox.gif">
            </td>
            <td width="1%" onclick="javascript:ShowCSTree(&quot;CS96&quot;)" nowrap="" align="center"
                valign="top" style="cursor: pointer" class="BorderLeftWhite BorderTopSilver Bold">
                <span class="NinePX">&nbsp;</span><span title="Minimize" id="exMMCS96" style="font-family: Arial;
                    font-size: 15pt; font-weight: bold">_</span><span class="NinePX">&nbsp;</span>
            </td>
            <td width="1%" onclick="javascript:CloseTree(&quot;CS96&quot;)" nowrap="" align="center"
                valign="middle" style="cursor: pointer" title="Hide" class="BorderLeftWhite BorderRightSilver BorderTopSilver Bold">
                &nbsp;x&nbsp;
            </td>
        </tr>
        <tr id="exCS96" name="exCS96" style="">
            <td id="exInfoCS96" name="exInfoCS96" colspan="6" align="center" valign="top" class="BorderLeftSilver BorderRightSilver questext2">
                <center>
                    <iframe id="ifrGraph96" name="ifrGraph96" frameborder="no" width="850px" height="460px"
                        src="DashboardGraph.aspx?ContentID=96"></iframe>
                </center>
            </td>
        </tr>
        <tr>
            <td colspan="6" class="BorderTopSilver FourPX">
                &nbsp;
            </td>
        </tr>
</table>--%>
