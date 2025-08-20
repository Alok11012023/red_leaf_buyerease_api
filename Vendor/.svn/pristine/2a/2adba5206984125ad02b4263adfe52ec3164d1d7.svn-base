<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.VendorRatingWeightageEntry" CodeFile="VendorRatingWeightageEntry.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrMatEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
		<link runat="server" id="cssLink" rel="stylesheet" type="text/css" />
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">    
     <script type="text/javascript" language="javascript">
         function OpenRawMatHelp(optionID, txtText, txtID, sItemTypeID, sItemCatgID, strPRowID) {
             var sURL, sParam, sSearchOn;
             sSearchOn = strPRowID != '' ? "Mat.pRowID<>\'" + strPRowID + "\'" : '';
             sParam = "OptionID=301068000&IdField=" + txtID + "&TextField=" + txtText + "&ItemTypeID=" + sItemTypeID + "&ItemCatgID=" + sItemCatgID + "&SearchOn=" + sSearchOn + "&intmode=2&NAVMode=6";
             OpenFormParamEx(jRootPath + "/Master/MaterialMaster/MaterialNavDtl.aspx", sParam, "", "toolbar=no, status=yes, scrollbars", 0);
         }
         function RawMaterial_OnHelpSelected() {
             var sID, aVal;
             sID = GetValueByID('hdRawMatID');
             aVal = sID.split('|');
             SetValueByID('hdRawMatID', '', allTrim(aVal[0]));
         }
         function OpenItemHelp1() {
             jsOpenHelp('965', 'txtItem', 'hdItemID', '', '', -1, 1, '');
         }

         function PrintDOC(jDocID, jMode, jModule) {

             switch (jMode) {
                 case 0:
                     window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&rptType=" + jDocID + "&OpenMode=1");
                     break;
                 case 1:
                     window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportEntry.aspx?OptionID=<%=strOptionID%>&pRowID=<%=strpRowID%>&module=" + jModule + "&rptType=" + jDocID + "");
                     break;
                 default:
                     window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/ReportViewer.aspx?OptionID=<%=strOptionID%>&ParamInfo=<%=strpRowID%>&rptType=" + jDocID + "");
             }
             return false;
         }

         function ParamList_Save() {
             var i, str = '', strFldSep = "!~|";
             
             for (i = 0; i < <%= iParameterCount %>; i++) 
             {                
                str += (IsBlank(str) ? "" : "|~!")
		        + GetValueByID('hdID_' + i)
		        + strFldSep + GetValueByID('txtWeight_' + i)
                + strFldSep + GetValueByID('txtMarks_' + i)
                + strFldSep + GetValueByID('txtSeq_' + i)
                + strFldSep + GetRatingConfig(GetValueByID('hdID_' + i))
             }
             SetValueByID('hdWeightage_Save', '', str);
             return true;
         }

         function GetRatingConfig(ParamaterID)
         {
            var str = '';
            for(i = 5; i > 0; i--)
            {
                str += (IsBlank(str) ? "" : "^")
                + ParamaterID
                + '_' + GetValueByID('hdRateConfigID_' + ParamaterID + '_' + i)
                + '_' + GetValueByID('txtGT_' + ParamaterID + '_' + i)
                + '_' + GetValueByID('txtLT_' + ParamaterID + '_' + i)
                + '_' + i
            }
            return str;
         }

         function ValidateItem()
         {
            if(IsBlank(GetValueByID('txtItem')))
            {
                alert('Please choose Item');
                return false;
            }
            return true;
         }
         function ValidateRating(txt)
         {
            if(txt.value > 5 || txt.value < 0)
            {
                txt.value = 0;
                alert('Please enter rating between 0 to 5');
            }
         }

         function PrintReport()
         {            
            SetAttributeByID('tblHeader', '', 'display', 'none');
            SetAttributeByID('tblFooter', '', 'display', 'none');
            SetAttributeByID('dvHeading', '', 'display', '');
            window.print();
            setTimeout(function(){
                SetAttributeByID('tblHeader', '', 'display', '');
                SetAttributeByID('dvHeading', '', 'display', 'none');
                SetAttributeByID('tblFooter', '', 'display', '');
            },100);
            
         }
     </script>     
     
		<form id="Form1" method="post" runat="server" onsubmit="return callsubmit()">

			<table id='tblHeader' cellspacing="0" cellpadding="1" border="0" width="100%">
			<!------------- Top Band----------------------------->
				<tr class="GroupHead" height="22">
					<td width="90%" nowrap align ="left"  colspan="7">
                    Vendor Rating Weightage Allocation						
					</td>
					<td width="10%" nowrap align="right">
						<input id="btnExit"  class="InputTopButton" onclick="javascript:CloseME()" type="button" value="Exit" name="btnExit">
					</td>
				</tr>

				<tr height='25px'>
					<td align="left" colspan="3" width="70%" valign="middle" class="BorderLeft BorderBottom questext2">&nbsp;
						<asp:label id="lblErrorMsg" Runat="server" Font-Bold="true" Font-Size="X-Small" ForeColor="Red"></asp:label>
					</td>
					<td noWrap colspan="5" width="30%" align="right" valign="middle" class="BorderRight BorderBottom questext2">&nbsp;
						<%'if intmode > 0 then%>
						<input type="submit" class="InputButtonBorder XXSmall" id="btnUpdate" value='Update' style='width:60px; height:20px; margin-right: 4px;' runat="server" name="btnUpdate" TabIndex='48' />
						<%'end if%>
					</td>
				</tr>                
                	
				</table>		
			
            <!--================ Parmaters List====================================================-->
                <%  
                    DisplayParameters()
                %>
             <!--============================================================================================-->    			
                
			<!--------------------------------------------------->

          <!-- Add Calender -->
            <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>                       
            <!------------------>

             <!-- --------------C1 Window--------------------------------------------------- -->
    <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True"
        OnEscPressedClose="True">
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
    <%        
           Response.Write("<input type='hidden' name='hdWeightage_Save' id='hdWeightage_Save' />")
        %>
		</form>
	</body>
</html>