<%@ Page Language="VB" AutoEventWireup="false" CodeFile="ImageBox.aspx.vb" Inherits="BuyerEaseBH.ImageBox" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml" style="height:100%">
<head runat="server">
    <base target="_self" />
    <link id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
    <script type="text/javascript" language="javascript">
        function ShowImages(QRHdrID, QRPOItemHdrID) {
            SetAttributeByID('imgDigitals', '', 'display', 'none');
            ImageBox_SelectedImgIndex = -1;
            jsC1Window_ShowWithOutUrl('C1Window1', '', 'Digitals ...', 1, false, true, 980, 615, true);
            showImage(1, QRPOItemHdrID);
        }

        function showImage(CalledFrom) {
            if ((CalledFrom == 0 && ImageBox_SelectedImgIndex < 1) || (CalledFrom == 1 && (ImageBox_SelectedImgIndex + 1) >= ImageBox_ImgArray.length)) return;
            ImageBox_SelectedImgIndex = (CalledFrom == 0 ? --ImageBox_SelectedImgIndex : ++ImageBox_SelectedImgIndex);
            SetAttributeByID('imgDigitals', '', 'src', jRootPath + '/ImageThumb/frmThumbNail.aspx?ImageName=' + ImageBox_ImgArray[ImageBox_SelectedImgIndex].split('~')[4] + '&Width=750&Height=505');
            SetAttributeByID('anchDigitals', '', 'href', jRootPath + '/Helps/DownloadFile.aspx?PathToken=' + ImageBox_ImgArray[ImageBox_SelectedImgIndex].split('~')[5] + '&FileName=Community/QRImages/' + ImageBox_ImgArray[ImageBox_SelectedImgIndex].split('~')[6]);

            SetAttributeByID('imgDigitals', '', 'display', '');

            SetAttributeByID('imgDigitalsLeft', '', 'display', (ImageBox_SelectedImgIndex > 0 ? '' : 'none'));
            SetAttributeByID('imgDigitalsRight', '', 'display', (ImageBox_SelectedImgIndex + 1 >= ImageBox_ImgArray.length ? 'none' : ''));
            //Set Title
            SetValueByID('tdImageBox_ImgTitle', 'html', ImageBox_ImgArray[ImageBox_SelectedImgIndex].split('~')[3]);

            //Set PO No, Item Descr
            SetValueByID('tdImageBox_ImgPONo', 'html', 'PO No. : ' + ImageBox_PONo + ',&nbsp;');
            SetValueByID('tdImageBox_ImgItem', 'html', 'Item Descr : ' + ImageBox_ItemDescr);
        }
    </script>
</head>
<body onload="pLoad()"  style="margin: 0 0 0 0;height:100%">
    <form id="form1" runat="server" style="height:100%">
    <div>
        <asp:ScriptManager ID="smInspectionIntimation" runat="server">
        </asp:ScriptManager>
    </div>
    <table width="100%" cellpadding="0" cellspacing="0" height="100%" border="0">
                        <tr style='height:35px;'>
                            <td  valign="middle" align="left" style="background-color:#eee;" width='10%'>
                            </td>
                            <td  width="80%" align="center" valign="middle">
                                <table style="font-size: 12px; color: #333;" width="100%" style="height:100%">
                                    <tr>
                                        <td nowrap style="width:1%">
                                            <div id="tdImageBox_ImgPONo" name="tdImageBox_ImgPONo"
                                                style="background-color: #F2F9FF;font-size: 12px; color: #333; padding: 4px; width: 100%; height: 25px; line-height: 25px;
                                                text-align: left;">
                                            </div>
                                        </td>
                                        <td>
                                        <div id="tdImageBox_ImgItem" name="tdImageBox_ImgItem" style="background-color:#F2F9FF;font-size: 12px; color: #333; padding:4px; width:100%; height:25px; line-height:25px; text-align:left;"></div>
                                        </td>
                                    </tr>
                                </table>
                            </td>
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                            </td>
                        </tr>
                        <tr style='height:35px;'>
                            <td  valign="middle" align="left" style="background-color:#eee;" width='10%'>
                            </td>
                            <td width="80%" id="tdImageBox_ImgTitle" style="font-size:12px; font-weight:bold; background-color:#F2F9FF; color:#444;" name="tdImageBox_ImgTitle" align="center" valign="middle">
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                            </td>
                        </tr>
                        <tr>
                            <td valign="middle" align="center" style="background-color:#eee;" width="10%">
                                <img id="imgDigitalsLeft" onclick='showImage(0);' style='cursor: pointer; display: none;'
                                    alt='' src="../SysImages/SliderLeftArrow.png" />
                            </td>
                            <td width="80%" align="center" valign="middle" height="100%">
                                <a id='anchDigitals' href='' target="_blank">
                                    <img id='imgDigitals' name='imgDigitals' alt='' src="" />
                                </a>
                            </td>
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">
                                <img id='imgDigitalsRight' onclick='showImage(1);' style='cursor: pointer;' alt=''
                                    src="../SysImages/SliderRightArrow.png" />
                            </td>
                        </tr>
                        <%--<tr style='height:50px;'>
                            <td valign="middle" align="center" style="background-color: #eee;" width='10%'>                                
                            </td>
                            <td>
                            </td>
                            <td valign="middle" align="center" style="background-color: #eee;" width="10%">                                
                            </td>
                        </tr>--%>
                    </table>
    </form>
</body>
</html>
