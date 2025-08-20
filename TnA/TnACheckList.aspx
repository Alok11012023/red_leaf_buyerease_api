<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.TnACheckList" CodeFile="TnACheckList.aspx.vb" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Calendar" TagPrefix="cal1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrTnACheckList" runat="server">
    <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" /> 
		<link id="cssLink" runat="server"  rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pload()" style="margin: 0 0 0 0">
    <div runat = "server">
	 <script type="text/javascript" language="javascript">

	     function OnChkDatesAll(jType) {
	         if (iActivityCheckkList_Count < 1) return;
	         var sDt, oChk, IsChecked, objHChk, iLoop;

	         sDt = (jType > 0 ? 'DiscussDt' : 'DoneDt');
	         IsChecked = GetValueByID('chkH' + sDt, 'chk');

	         for (iLoop = 0; iLoop < iActivityCheckkList_Count; iLoop++) {
	             oChk = GetObjectByID('chk' + sDt + '_' + iLoop);
	             if (oChk != null && !oChk.disabled) {
	                 oChk.checked = IsChecked;
	                 SetRowDate(jType, iLoop);
	             }
	         }//For Loop
	     }

	     function SetHdrDate(jType) {
	         if (iActivityCheckkList_Count < 1) return;
	         var sDt, dtHdr, hdHdr2, iLoop;

	         sDt = (jType > 0 ? 'DiscussDt' : 'DoneDt');

	         dtHdr = GetObjectByID("txtH" + sDt);
	         hdHdr2 = GetObjectByID("hdH" + sDt + "2");

	         if (dtHdr == null) return;
	         ValidatingDateField(dtHdr, 0, "hdH" + sDt, 0, 0);
	         if (IsBlank(dtHdr.value)) return;
	         if (hdHdr2 != null && allTrim(dtHdr.value) == allTrim(hdHdr2.value)) return;
	         if (hdHdr2 != null) hdHdr2.value = dtHdr.value;

	         for (iLoop = 0; iLoop < iActivityCheckkList_Count; iLoop++) {
	             SetRowDate(jType, iLoop);
	         } //For loop
	     }

            
    function SetRowDate(jType, jIdx)
        {
            var sDt, oDt, IsChecked, sHdrDtVal = '', objChk, objDt, oSpnInfo, valHDt, sHDate;
            sDt = (jType > 0 ? 'DiscussDt' : 'DoneDt');

            IsChecked = GetValueByID('chk' + sDt + '_' + jIdx, 'chk');
            if (IsChecked) sHdrDtVal = GetValueByID('txtH' + sDt);
            if (IsChecked && IsBlank(sHdrDtVal)) sHdrDtVal = GetSystemDateV5(0);

            oDt = GetObjectByID('txt' + sDt + '_' + jIdx);
            if (oDt != null && !oDt.readOnly && !oDt.disabled) {
                oDt.value = sHdrDtVal;
                SetValueByID('hd' + sDt + '_' + jIdx, '', sHdrDtVal);
                checkDoneDate(jType, jIdx);
            }

            SetAttributeByID('txtCheckListRemarks_'+jIdx, '', 'visibility', ((GetValueByID('chkDiscussDt_' + jIdx,'chk') || GetValueByID('chkDoneDt_' + jIdx,'chk'))? '' : 'hidden'));
      }

      function checkDoneDate( jType, jIdx)
        {
    	    var sDt, oDt;
            sDt =  (jType > 0 ? 'DiscussDt' : 'DoneDt');
            oDt = GetObjectByID('txt' + sDt + '_' + jIdx);
            if (oDt != null && !oDt.readOnly && !oDt.disabled)
                ValidatingDateField(oDt, 0, "hd" + sDt + '_' + jIdx, 0, 0);
            SetValueByID('chk' + sDt + '_' + jIdx, 'chk', !IsBlank(oDt.value));
            SetAttributeByID('txtCheckListRemarks_' + jIdx, '', 'visibility', ((GetValueByID('chkDiscussDt_' + jIdx, 'chk') || GetValueByID('chkDoneDt_' + jIdx, 'chk')) ? '' : 'hidden'));
        }   

    function SaveCheckList()
        {
            if(iActivityCheckkList_Count < 1) return;
		    var str='', jFldSep='|', iLoop;

            for (iLoop = 0; iLoop < iActivityCheckkList_Count; iLoop++) {
                str += ((IsBlank(str)) ? '' : '|~!')
				    + GetValueByID('hdCheckListID_' + iLoop, '')
				    + jFldSep + GetValueByID('hdCheckListRowID_' + iLoop, '')
                    + jFldSep + getNumeric(GetValueByID('chkDiscussDt_' + iLoop, 'nchk'))
                    + jFldSep + GetValueByID('txtDiscussDt_' + iLoop)
                    + jFldSep + getNumeric(GetValueByID('chkDoneDt_' + iLoop, 'nchk'))
                    + jFldSep + GetValueByID('txtDoneDt_' + iLoop)
                    + jFldSep + GetValueByID('txtCheckListRemarks_' + iLoop)
                    + jFldSep + getNumeric(GetValueByID('chkEnable_' + iLoop, 'nchk'));
            }
            SetValueByID('hdSaveDtl','',str);
            GetObjectByID('btnUpdate').click();
        }
        </script>
    </div>
	<form id="Form1" method="post" runat="server">
        <asp:ScriptManager ID="scmMaster" runat="server" EnablePageMethods="true"></asp:ScriptManager>
			<%
			    DisplayPOItemHeader()
			    DisplayTnACheckList()
			    ' ======================================================================================================

			    Response.Write("<input type='hidden' id='hdSaveDtl' name='hdSaveDtl' />")
			%>
			<% If lblErrorMsg.Visible Then %>
			    <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="X-Small" ForeColor="Red"></asp:label>
			<% End If %>

            <input type="button" name="btnUpdate" id="btnUpdate" value="Update" runat="server" style="Width: 0px; Height: 0px; visibility: hidden" />
            <cal1:C1Calendar ID="c1DatePickerControl" BorderColor="Black" runat="server" 
                Height="170px" Width="200px" 
                WeekDayFormat="FirstTwoLetters" ShowWeekNumbers="false" PopupMode="true"  ToolTipDateFormat="dd-MM-yyyy" 
                VisualStyle="Office2007Blue" VisualStylePath="~/App_Themes/" 
                UseEmbeddedVisualStyles="true"  CultureInfo="en-US" 
                ClientOnAfterClose="HideC1Calendar">
            </cal1:C1Calendar>
		</form>
	</body>
</html>
