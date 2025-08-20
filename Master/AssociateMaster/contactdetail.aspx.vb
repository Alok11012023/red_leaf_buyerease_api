Namespace BuyerEaseBH

    Partial Class ContactDetail
        Inherits System.Web.UI.Page

#Region " Class level variables "
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As DataSet
        Public dtContDtl, dtContRoles, dtRoles, dtDept, dtFormConfig As New DataTable

        Public strGenTypeID, strOptionID, strParam, strAssoType, strAssoID As String
        Public strpRowID, strAddrType, strNumVal, strProfile, strContDescr, strAuditLog As String
        Public strAssociateTypeID As String
        Public intMode, intErrorCode, intAction, intDtFormat, intTotalLicensesUsed, intTotalLicensesBought, IsTabView As Integer

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(ContactDetail))

            Dim arrParam(), strHid, arrHid(), strAssoTypeQry As String

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strGenTypeID = Trim(Request("GenTypeID"))
            strOptionID = Trim(Request("OptionID"))
            strParam = Trim(Request("Param"))
            strAssoType = Trim(Request("AssoType"))
            strAssoID = Trim(Request("AssoID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("Mode"))
            strAddrType = Trim(Request("AddrType"))
            strNumVal = Trim(Request("NumVal"))
            strAssociateTypeID = Trim(Request("AssociateTypeID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            arrParam = Split(strParam, "|")
            If arrParam.Length < 2 Then ReDim Preserve arrParam(1)

            strHid = Request("hidsub")
            If strHid <> "" Then
                arrHid = Split(strHid, ",")
                If arrHid.Length < 5 Then ReDim Preserve arrHid(4)
                strGenTypeID = arrHid(0)
                strAssoID = arrHid(1)       ' AssoID
                strAssoType = arrHid(2)     ' associate type 
                strAddrType = arrHid(3)     ' Address Type of the associate type
                intMode = Val(arrHid(4))
                strpRowID = arrHid(5)
            End If

            If CommonFxn.User.ContactType > 0 Then
                strAssoID = CommonFxn.User.ContactID
                strAssoType = IIf(CommonFxn.User.ContactType = 2, "02", "01")
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strpRowID = CommonFxn.User.AssoContactID
            End If
            ' --------------------------------------------------

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)

            ErrorCode2Msg()
            Me.Title = Replace(strProfile, "'", "&#39;") & " - " & Replace(strContDescr, "'", "&#39;") & " Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("ASSOCONTACT")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("ASSOCONTACT")
            BuildClientSideScript()
        End Sub
#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region
#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strSql As String

            ' ==== Validate Associate & Contact Type ===================================================================
            ' -- Validate Associate Entry Rights -----------------------------------
            strSql = " Select sys.SubDescr as SubDescr " & _
                " from Sysdata22 sys " & _
                " /*Inner join UserRight Usr on Usr.optionID='" & strOptionID & "' " & _
                "       And Usr.UserID='" & CommonFxn.User.ID & "' and Usr.ExtraParam = sys.SubID */ " & _
                " Where sys.GenID ='31' And sys.MainID = '" & strGenTypeID & "'  And sys.SubID = '" & strAssociateTypeID & "' "
            ' ----------------------------------------------------------------------
            ' ---- Get Contact Type Description ------------------------------------
            strSql &= "               " & Chr(253) & "           " & _
                " Select ISNULL(ud.SubDescr,sys.SubDescr) As SubDescr, sys.numVal1 from sysdata22 sys " & _
                " Left join UserData22 ud on ud.GenID = sys.GenID And ud.MainID = sys.MainID And ud.SubID = sys.SubID " & _
                " Where sys.GenID='34' And sys.MainID ='" & strAssociateTypeID & "' And sys.SubID='" & strAddrType & "' "
            ' ----------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            If Dataset.Tables(0).Rows.Count < 1 Then Return False

            strProfile = Dataset.Tables(0).Rows(0).Item("SubDescr")
            If Dataset.Tables(1).Rows.Count > 0 Then
                strContDescr = Dataset.Tables(1).Rows(0).Item("SubDescr")
            End If
            ' ==========================================================================================================

            ' ==== Load Details ========================================================================================
            ' ---- Get Contact Details ---------------------------------------------
            strSql = "Select h.DisplayName As AssoDescr, ISNULL(c.pRowID,'') As pRowID, " & _
                " ISNULL(c.ContType,'') As ContType, ISNULL(ISNULL(ud.SubDescr,sys.SubDescr),'') As ContTypeName, " & _
                " ISNULL(c.Name,'') as Name, ISNULL(c.DisplayName,'') As DisplayName, " & _
                " ISNULL(c.Designation,'') as Title, ISNULL(c.DirectNo,'') as DirectNo, " & _
                " ISNULL(c.DeptID,'') as DeptID, ISNULL(c.Department,'') as Department, " & _
                " ISNULL(c.StationAtID,'') As OfficeID, ISNULL(aAdd.DisplayName,'') As Office, " & _
                " ISNULL(c.Extension,'') as Extension, ISNULL(c.MobileNo,'') as MobileNo, ISNULL(c.Email,'') As Email, " & _
                " ISNULL(c.WebURL,'') As WebURL, ISNULL(c.ResiAddress,'') As Address, " & _
                " ISNULL(c.City,'') As City, ISNULL(c.Zip,'') As Zip, ISNULL(c.State,'') As State, " & _
                " ISNULL(c.CountryID,'') as CountryID, ISNULL(gdCountry.MainDescr,'') CountryName, " & _
                " ISNULL(c.PhoneNo1,'') As PhoneNo1, ISNULL(c.PhoneNo2,'') As PhoneNo2, " & _
                " ISNULL(c.PhoneNo3,'') As PhoneNo3, ISNULL(c.Fax,'') As Fax, c.DateOfBirth, " & _
                " c.DateOfAnniv, ISNULL(c.Remarks,'') as Remarks, ISNULL(c.ChrVal1,'') as CustomerCode," & _
                " ISNULL(c.CityCode,'') as CityCode, ISNULL(c.CountryCode,'') as CountryCode, " & _
                " " & _
                " ISNULL(ld.pUserID,'') As LoginID, ld.LeaseTill, " & _
                " ISNULL(DateDiff(d,ld.LeaseTill,getdate()),0) As IsLeaseExpired, ISNULL(ld.recEnable,0) As LoginEnable, " & _
                " ISNULL(ld.LoginName,'') As LoginName, ISNULL(ld.UserName,'') As LoginUserName, " & _
                " " & _
                " ISNULL(c.recEnable,1) as recEnable, DateAdd(ss," & CommonFxn.User.TimeDiff & ",c.recDt) recDt, " & _
                " dateadd(ss," & CommonFxn.User.TimeDiff & ",c.recAddDt) recAddDt, ISNULL(um.UserName,'') As recUserName " & _
                " From AssoHeader h " & _
                " Left Join AssoContact c On c.AssoID=h.pRowID And c.pRowID='" & strpRowID & "' " & _
                " Left Join gdCountry gdCountry on c.CountryID = gdCountry.pGenRowID " & _
                " Left Join AssoAddress aAdd on aAdd.pRowID = c.StationAtID " & _
                " Left Join sysData22 sys on sys.GenID='34' and sys.MainID=c.AssoType and sys.SubID=c.ContType " & _
                " Left join UserData22 ud on ud.GenID = sys.GenID And ud.MainID = sys.MainID And ud.SubID = sys.SubID " & _
                " Left outer join UserMaster ld On ld.fContactID = c.AssoID And ld.fCommunityID = c.pRowID " & _
                " Left outer join UserMaster um On um.pUserID = c.recUser " & _
                " Left Join AssoDepartment AD on AD.pRowID = c.DeptID " & _
                " Where h.pRowID='" & strAssoID & "' and h.AssociateTypeID = '" & strAssociateTypeID & "'"
            ' ----------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtContDtl = Dataset.Tables(0)
            If dtContDtl.Rows.Count < 1 Then Return False
            If Trim(dtContDtl.Rows(0).Item("ContTypeName")) <> "" Then strContDescr = Trim(dtContDtl.Rows(0).Item("ContTypeName"))
            If Trim(strContDescr) = "" Then Return False
            ' ==========================================================================================================

            If Trim(dtContDtl.Rows(0).Item("pRowID")) = "" Then
                intMode = 1
            Else
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtContDtl.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtContDtl.Rows(0).Item("recAddDt") < dtContDtl.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtContDtl.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtContDtl.Rows(0).Item("recUserName"))
            End If

            If intMode = 1 Then
                If strAssoType = "04" And CommonFxn.User.ContactType > 1 Then Return False ' Vendor cannot add 
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strAssociateTypeID) Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strAssociateTypeID), 2, 0)
            End If

            ' -- Get User License Information --------------------------------------
            intTotalLicensesBought = CommonFxn.User.LoadLicenseAllocated(Val(strAssociateTypeID))
            intTotalLicensesUsed = CommonFxn.User.LoadLicenseConsumed(Val(strAssociateTypeID))
            ' ----------------------------------------------------------------------

            ' ==== Load Contact Roles & Responsibilities ===============================================================
            ' ---- Load Contact Roles ----------------------------------------------
            strSql = " Select acr.RoleID, ISNULL(acr.AssoDeptID,'') As AssoDeptID, 1 As IsSelected, 0 As recDirty " & _
                " From AssoContactRoles acr " & _
                " Where acr.AssoID = '" & strAssoID & "' And acr.AssoContactID = '" & Trim(dtContDtl.Rows(0).Item("pRowID")) & "' " & _
                " Order By RoleID, AssoDeptID "
            ' ----------------------------------------------------------------------

            ' ---- Load Roles ------------------------------------------------------
            strSql &= "               " & Chr(253) & "           " & _
                " Select sys.SubID As RoleID, ISNULL(ur.SubDescr,sys.SubDescr) As DtlDescr " & _
                " From SysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Where sys.GenID='35' And sys.MainID='" & Trim(strAssociateTypeID) & "' " & _
                "       And ISNULL(ur.numVal1,sys.numVal1)=1 " & _
                " Order by sys.AddOnInfo, sys.SubID "
            ' ----------------------------------------------------------------------

            ' ---- Load Departments ------------------------------------------------
            strSql &= "            " & Chr(253) & "            " & _
                " Select ISNULL(asd.pRowID,'') as AssoDeptID, " & _
                " ISNULL(asd.DeptID,'') as DeptID, ISNULL(gdDept.MainDescr,'') As DtlDescr " & _
                " From AssoDepartment asd " & _
                " Inner Join GenMst gdDept On gdDept.GenID = '315' And gdDept.pGenRowID = asd.DeptID " & _
                " Where asd.AssoID = '" & strAssoID & "' And asd.AssoMainID = '" & strAssociateTypeID & "' " & _
                " Order By DtlDescr "
            ' ----------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtContRoles = Dataset.Tables(0)
            dtRoles = Dataset.Tables(1)
            dtDept = Dataset.Tables(2)
            ' ==========================================================================================================

            btnUpdate.Visible = intMode > 0
            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayContactDetails()
            '================= Contact Details =============================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' -- Asso Name, Code, Active -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap class='BorderLeftSilver BorderRight BorderTop questext2' width='2%'>&nbsp;" & Trim(strProfile) & "&nbsp;</td>")
            Response.Write("<td noWrap colspan='2' class='BorderRight BorderTop questext2 Bold'>")
            Response.Write("" & Replace(dtContDtl.Rows(0).Item("AssoDescr"), "'", "&#39;") & "&nbsp;")
            Response.Write("</td>")
            Response.Write("<td noWrap width='2%' class='BorderRight BorderTop questext2'>&nbsp;Code&nbsp;</td>")
            Response.Write("<td noWrap colspan='3' class='BorderRightSilver BorderTop questext2'>")
            Response.Write("<input id='txtCustomerCode' name='txtCustomerCode' type='text' maxLength='100' value='" & Replace(dtContDtl.Rows(0).Item("CustomerCode"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='BorderRight InputNoBorder questext2' style='width:80%' TabIndex='7' />&nbsp;&nbsp;")
            Response.Write("<input type='checkbox' name='chkContrecEnable' id='chkContrecEnable' value='1' " & IIf(dtContDtl.Rows(0).Item("recEnable") = 0, "", "checked") & " " & IIf(intMode > 0, "", "disable") & " />")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkContrecEnable)'>Active</a>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------

            ' -- Contact Name, Title ---------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='2%' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & strContDescr & " Name<sup>*</sup>&nbsp;</td>")
            Response.Write("<td noWrap colspan='2' class='BorderRight BorderTop questext2'>")
            Response.Write("<input id='txtName' name='txtName' type='text' maxLength='100' value='" & Replace(dtContDtl.Rows(0).Item("Name"), "'", "&#39;") & "' onblur='javascript:Name()' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder Bold' style='width:100%' TabIndex='1' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='2%' class='BorderRight BorderTop questext2'>&nbsp;Title&nbsp;</td>")
            Response.Write("<td noWrap colspan='3' class='BorderRightSilver BorderTop questext2'>")
            Response.Write("<input id='txtTitle' name='txtTitle' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("Title"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='7' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------

            ' -- Display Name, Office --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='2%' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;Display As&nbsp;</td>")
            Response.Write("<td noWrap colspan='2' class='BorderRight BorderTop questext2'>")
            Response.Write("<input id='txtDispName' name='txtDispName' type='text' maxLength='100' value='" & Replace(dtContDtl.Rows(0).Item("DisplayName"), "'", "&#39;") & "' onblur='javascript:Name()' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='2' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='2%' class='BorderRight BorderTop questext2'>&nbsp;Office&nbsp;</td>")
            Response.Write("<td noWrap colspan='2' class='BorderTop questext2'>")
            Response.Write("<input id='txtOffice' name='txtOffice' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("Office"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " readonly class='InputNoBorder questext2' style='width:100%' >")
            Response.Write("<input id='hdOID' type='hidden' name='hdOID' value='" & dtContDtl.Rows(0).Item("OfficeID") & "'>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' class='BorderRightSilver BorderTop questext2'>")
            If intMode <> 0 Then
                Response.Write("<img style='cursor: pointer' onclick='javascript:OfficeHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='8'>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------

            ' -- Direct No. Extension, Mobile No. --------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;Direct No.&nbsp;</td>")
            Response.Write("<td nowrap colspan='2' class='BorderRight BorderTop questext2'>")
            Response.Write("<input id='txtDirectNo' name='txtDirectNo' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("DirectNo"), "'", "&#39;") & "' onblur='checkPhone(this,1)' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100px' TabIndex='4' />")
            Response.Write("<small>&nbsp;x</small>")
            Response.Write("<input id='txtExtNo' name='txtExtNo' type='text' maxLength='5' value='" & Replace(dtContDtl.Rows(0).Item("Extension"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:50px' TabIndex='5' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='2%' class='BorderRight BorderTop questext2'>&nbsp;Mobile&nbsp;</td>")
            Response.Write("<td noWrap colspan='3' class='BorderRightSilver BorderTop questext2'>")
            Response.Write("<input id='txtMobile' name='txtMobile' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("MobileNo"), "'", "&#39;") & "' onblur='checkPhone(this,1)' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='9' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------

            ' -- Email, Web URL --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='2%' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;Email&nbsp;</td>")
            Response.Write("<td noWrap colspan='2' class='BorderRight BorderTop questext2'>")
            Response.Write("<input id='txtMail' name='txtMail' type='text' maxLength='100' value='" & Replace(dtContDtl.Rows(0).Item("Email"), "'", "&#39;") & "' onblur='checkEmail(this,1)' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='6' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='2%' class='BorderRight BorderTop questext2'>&nbsp;Web&nbsp;</td>")
            Response.Write("<td noWrap colspan='3' class='BorderRightSilver BorderTop questext2'>")
            Response.Write("<input id='txtUrl' name='txtUrl' type='text' maxLength='100' value='" & Replace(dtContDtl.Rows(0).Item("WebUrl"), "'", "&#39;") & "' onblur='checkWebURL(this,1)' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='10' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------
            '  Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Contact Details =======================================================

        End Sub
        Public Sub DisplayLoginDetails()
            If Trim(dtContDtl.Rows(0).Item("pRowID")) = "" Or InStr("__01__02__21__", strAssociateTypeID) < 1 Or intTotalLicensesBought < 0 Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "LoginDetails")
            Response.Write("<table name='exHdrLoginDetails' id='exHdrLoginDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "LoginDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgLoginDetails' id='exImgLoginDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='LoginDetails' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "LoginDetails" & Chr(34) & ")'>")
            Response.Write(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.ProjectName) & " Login Details")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "LoginDetails" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exLoginDetails' id='exLoginDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver BorderRightSilver'>")
            '================= Login Details ============================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            If Trim(dtContDtl.Rows(0).Item("LoginID")) <> "" Then
                Response.Write("<tr>")
                Response.Write("<td noWrap width='1%' align='left' class='BorderRight questext2'>&nbsp;Login ID&nbsp;</td>")
                Response.Write("<td noWrap width='1%' align='left' class='BorderRight questext2 Bold'>&nbsp;")
                Response.Write("<a class='AncHomePage' " _
                    & " href='javascript:CallForms(" & Chr(34) & "USERENTRY" & Chr(34) & ", " _
                    & " " & Chr(34) & Trim(dtContDtl.Rows(0).Item("LoginID")) & Chr(34) & ", " _
                    & " " & Chr(34) & Val(strAssociateTypeID) & Chr(34) & ", " _
                    & " " & Chr(34) & Trim(strAssoID) & Chr(34) & ")'>")
                Response.Write("" & Trim(CommonFxn.DecrypStr("", dtContDtl.Rows(0).Item("LoginName"), 50)) & "</a>")
                Response.Write("&nbsp;&nbsp;</td>")
                Response.Write("<td noWrap width='1%' align='left' class='BorderRight questext2'>&nbsp;&nbsp;&nbsp;Lease Till&nbsp;</td>")
                Response.Write("<td noWrap width='1%' align='left' class='BorderRight questext2'>")
                If dtContDtl.Rows(0).Item("LoginEnable") = 0 Then
                    Response.Write("&nbsp;<span class='ErrorMessage Bold'>Deactivated</span>&nbsp;")
                ElseIf IsDBNull(dtContDtl.Rows(0).Item("LeaseTill")) Then
                    Response.Write("&nbsp;Unlimited&nbsp;")
                Else
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtContDtl.Rows(0).Item("LeaseTill"), intDtFormat, True, False) & "&nbsp;")
                    If dtContDtl.Rows(0).Item("IsLeaseExpired") > 0 Then Response.Write("<sup class='ErrorMessage Bold'>Expired</sup>&nbsp;")
                End If
                Response.Write("&nbsp;&nbsp;</td>")
                Response.Write("<td noWrap width='96%' align='right' class='questext2'>")
                Response.Write("<a class='questions' " _
                    & " href='javascript:CallForms(" & Chr(34) & "SETPWD" & Chr(34) & ", " _
                    & " " & Chr(34) & Trim(dtContDtl.Rows(0).Item("LoginID")) & Chr(34) & ", " _
                    & " " & Chr(34) & Val(strAssociateTypeID) & Chr(34) & ", " _
                    & " " & Chr(34) & Trim(strAssoID) & Chr(34) & ")'>Set Password</a>")
                Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
                Response.Write("<a class='questions' " _
                    & " href='javascript:CallForms(" & Chr(34) & "USERRIGHT" & Chr(34) & ", " _
                    & " " & Chr(34) & Trim(dtContDtl.Rows(0).Item("LoginID")) & Chr(34) & ", " _
                    & " " & Chr(34) & Val(strAssociateTypeID) & Chr(34) & ", " _
                    & " " & Chr(34) & Trim(strAssoID) & Chr(34) & ")'>Access Rights</a>")
                Response.Write("<span class='questext2'>&nbsp;|&nbsp;</span>")
                Response.Write("<a class='questions' " _
                    & " href='javascript:CallForms(" & Chr(34) & "SETQUICKLINK" & Chr(34) & ", " _
                    & " " & Chr(34) & Trim(dtContDtl.Rows(0).Item("LoginID")) & Chr(34) & ", " _
                    & " " & Chr(34) & Val(strAssociateTypeID) & Chr(34) & ", " _
                    & " " & Chr(34) & Trim(strAssoID) & Chr(34) & ")'>Quick Links</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
            Else
                Dim blnCreateNow As Boolean
                blnCreateNow = Trim(dtContDtl.Rows(0).Item("LoginName")) <> ""
                Response.Write("<tr name='trCreateID' id='trCreateID' style='display: " & IIf(blnCreateNow, "none", "") & "'>")
                Response.Write("<td noWrap colspan='5' width='100%' align='center' class='NinePX Italic'>")
                Response.Write("&nbsp;<input type='button' id='btnCreateLoginID' name='btnCreateLoginID' " _
                    & " " & IIf(intMode > 0 And (intTotalLicensesUsed < intTotalLicensesBought Or intTotalLicensesBought = 0), " onclick='CreateLoginID(true)' ", " disabled ") & " " _
                    & " style='width: 120px; height: 20px; margin-bottom: 2px; margin-top: 2px' " _
                    & " class='InputButtonBorder XXSmall' value='Create Login ID' TabIndex='125' />&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr name='trCreateNow' id='trCreateNow' style='display: " & IIf(blnCreateNow, "", "none") & "'>")
                Response.Write("<td noWrap width='40%' colspan='2' align='right' class='questext2'>&nbsp;Login ID&nbsp;</td>")
                Response.Write("<td noWrap width='10%' align='left' class=''>")
                Response.Write("<input id='txtNewLoginName' name='txtNewLoginName' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("LoginName"), "'", "&#39;") & "' class='InputBorder questext2' style='width:100px' TabIndex='126' />")
                Response.Write("</td>")
                Response.Write("<td noWrap width='50%' colspan='2' align='left' class='NinePX Italic'>")
                Response.Write("&nbsp;<input type='button' id='btnCreateNow' name='btnCreateNow' " _
                    & " " & IIf(intMode > 0, " onclick='CreateLoginIDNow()' ", " disabled ") & " " _
                    & " style='width: 60px; height: 20px; margin-bottom: 2px; margin-top: 2px' " _
                    & " class='InputButtonBorder XXSmall' value='Create' TabIndex='127' />&nbsp;")
                Response.Write("&nbsp;<input type='button' id='btnCreateNow' name='btnCreateNow' " _
                    & " " & IIf(intMode > 0, " onclick='CreateLoginID(false)' ", " disabled ") & " " _
                    & " style='width: 60px; height: 20px; margin-bottom: 2px; margin-top: 2px' " _
                    & " class='InputButtonBorder XXSmall' value='Cancel' TabIndex='127' />&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            If Trim(dtContDtl.Rows(0).Item("LoginID")) = "" Or dtContDtl.Rows(0).Item("LoginEnable") = 0 Or dtContDtl.Rows(0).Item("IsLeaseExpired") > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='5' width='100%' align='center' class='silver questext2'>")
                Response.Write("&nbsp;[Total " & IIf(intTotalLicensesUsed > 0, Format(intTotalLicensesUsed, "##,##0"), "ZERO") & " licenses used")
                If intTotalLicensesBought > 0 Then Response.Write("&nbsp;of&nbsp;" & Format(intTotalLicensesBought, "##,##0") & " licenses allocated")
                Response.Write("]&nbsp;</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
            '================= End - Login Details ======================================================
            Response.Write("</td></tr>")

            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplayRolesNResponsibilities()
            If Trim(dtContDtl.Rows(0).Item("pRowID")) = "" Or InStr("__01__02__21__", strAssociateTypeID) < 1 Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "RolesNResponsibilities")
            Response.Write("<table name='exHdrRolesNResponsibilities' id='exHdrRolesNResponsibilities' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "RolesNResponsibilities" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgRolesNResponsibilities' id='exImgRolesNResponsibilities' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='RolesNResponsibilities' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "RolesNResponsibilities" & Chr(34) & ")'>")
            Response.Write("Roles & Responsibilities")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "RolesNResponsibilities" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exRolesNResponsibilities' id='exRolesNResponsibilities' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver BorderRightSilver'>")
            '================= Roles & Responsibilities ============================================================
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            DisplayRoleMatrix()
            Response.Write("</table>")
            '================= End - Roles & Responsibilities ======================================================
            Response.Write("</td></tr>")

            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Private Sub DisplayRoleMatrix()
            Dim intLoop, intCol, intRow, IsSelected As Integer
            Dim dtCol, dtRow As DataTable
            Dim strClassName, strRoleID, strAssoDeptID As String

            If dtDept.Rows.Count > dtRoles.Rows.Count Then
                dtCol = dtRoles : dtRow = dtDept
            Else
                dtCol = dtDept : dtRow = dtRoles
            End If

            ' ================= Column Heading =====================================================================
            If dtCol.Rows.Count > 0 Then
                Response.Write("<tr>")
                Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderLeftWhite BorderRightWhite XXSmall Bold'>&nbsp;</td>")
                For intCol = 0 To dtCol.Rows.Count
                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>")
                    If intCol = 0 Then
                        Response.Write("All" & IIf(dtDept.Rows.Count > dtRoles.Rows.Count, " Roles", IIf(dtDept.Rows.Count > 0, " Dept", "")) & "")
                    Else
                        Response.Write("" & Trim(dtCol.Rows(intCol - 1).Item("DtlDescr")) & "")
                    End If
                    Response.Write("</td>")
                Next
            End If
            ' ================= End - Column Heading ===============================================================

            ' ================= Rows ===============================================================================
            intLoop = 0
            For intRow = 0 To dtRow.Rows.Count
                Response.Write("<tr>")
                strClassName = "questext2"
                If intRow = 0 Then
                    strClassName &= " silver BorderRightWhite Bold"
                    If dtCol.Rows.Count < 1 Then strClassName &= " BorderTopWhite"
                Else
                    strClassName &= " BorderBottom BorderRight"
                End If

                Response.Write("<td align='left' valign='middle' class='" & strClassName & IIf(intRow = 0, " BorderLeftWhite", " BorderLeft") & "'>&nbsp;")
                If intRow = 0 Then
                    Response.Write("" & Trim(dtContDtl.Rows(0).Item("AssoDescr")) & "")
                Else
                    Response.Write("" & Trim(dtRow.Rows(intRow - 1).Item("DtlDescr")) & "")
                End If
                Response.Write("&nbsp;</td>")
                For intCol = 0 To dtCol.Rows.Count
                    strRoleID = "" : strAssoDeptID = ""
                    If dtDept.Rows.Count > dtRoles.Rows.Count Then
                        If intCol > 0 Then strRoleID = dtCol.Rows(intCol - 1).Item("RoleID")
                        If intRow > 0 Then strAssoDeptID = dtRow.Rows(intRow - 1).Item("AssoDeptID")
                    Else
                        If intRow > 0 Then strRoleID = dtRow.Rows(intRow - 1).Item("RoleID")
                        If intCol > 0 Then strAssoDeptID = dtCol.Rows(intCol - 1).Item("AssoDeptID")
                    End If

                    IsSelected = dtContRoles.Select("RoleID = '" & Trim(strRoleID) & "' And AssoDeptID = '" & Trim(strAssoDeptID) & "' And IsSelected > 0").Length

                    Response.Write("<td align='center' valign='middle' class='" & strClassName & "'>")
                    Response.Write("<input type='checkbox' id='chkAssoRole' name='chkAssoRole' " _
                        & " " & IIf(IsSelected > 0, " checked ", "") & " " _
                        & " " & IIf(intMode > 0, " onclick='CheckChild(" & intLoop & ")' ", " disabled ") & " />")
                    Response.Write("<input type='hidden' id='hdAssoDeptID' name='hdAssoDeptID' value='" & Trim(strAssoDeptID) & "' />")
                    Response.Write("<input type='hidden' id='hdRoleID' name='hdRoleID' value='" & Trim(strRoleID) & "' />")
                    Response.Write("</td>")
                    intLoop += 1
                Next
            Next
            ' ----------------------------------------------------------------------
            ' ================= End - Rows =========================================================================

        End Sub
        Public Sub DisplayPersonalDetails()
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "PersonalDetails")
            Response.Write("<table name='exHdrPersonalDetails' id='exHdrPersonalDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "PersonalDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPersonalDetails' id='exImgPersonalDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='PersonalDetails' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "PersonalDetails" & Chr(34) & ")'>")
            Response.Write("Personal Details")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "PersonalDetails" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exPersonalDetails' id='exPersonalDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver BorderRightSilver'>")
            '================= Personal Details ============================================================
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' -- Address, Country Code, & Area Code ------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap rowspan='5' width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Address&nbsp;</td>")
            Response.Write("<td noWrap width='40%' rowspan='3' colspan='5' class='BorderRight BorderBottom'>")
            Response.Write("<textarea id='txtAddress' name='txtAddress' rows='4' cols='80' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,250)' TabIndex='11'>" & dtContDtl.Rows(0).Item("Address") & "</textarea>")
            Response.Write("</td>")
            Response.Write("<td nowrap class='BorderRight BorderBottom questext2'>&nbsp;Code&nbsp;</td>")
            Response.Write("<td nowrap class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtCCode' style='width:40px' value='" & Replace(dtContDtl.Rows(0).Item("CountryCode"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' type='text' maxLength='10' name='txtCCode' TabIndex='16'>-")
            Response.Write("<input id='txtCityCode' style='width:40px' value='" & Replace(dtContDtl.Rows(0).Item("CityCode"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' type='text' maxLength='10' name='txtCityCode' TabIndex='17'>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Phone 1 ---------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='2%' rowspan='3' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;Phone&nbsp;</td>")
            Response.Write("<td noWrap class='BorderRight BorderBottom'>")
            Response.Write("<input id='txtPhone1' name='txtPhone1' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("PhoneNo1"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " onblur='checkPhone(this,1)'  class='InputNoBorder questext2' style='width:110px' TabIndex='18' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Phone 2 ---------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap class='BorderRight BorderBottom'>")
            Response.Write("<input id='txtPhone2' name='txtPhone2' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("PhoneNo2"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " onblur='checkPhone(this,1)' class='InputNoBorder questext2' style='width:110px' TabIndex='19' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- City & Zip & Phone 3 --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' class='BorderRight BorderBottom questext2'>&nbsp;City&nbsp;</td>")
            Response.Write("<td noWrap width='40%' class='BorderRight BorderBottom'>")
            Response.Write("<input id='txtCity' name='txtCity' type='text' maxLength='60' value='" & Replace(dtContDtl.Rows(0).Item("City"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100px' TabIndex='12' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' class='BorderRight BorderBottom questext2'>&nbsp;Zip&nbsp;</td>")
            Response.Write("<td noWrap colspan='2' class='BorderRight BorderBottom'>")
            Response.Write("<input id='txtZip' name='txtZip' type='text' maxLength='20' value='" & Replace(dtContDtl.Rows(0).Item("Zip"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='13' />")
            Response.Write("</td>")

            Response.Write("<td noWrap class='BorderRight BorderBottom'>")
            Response.Write("<input id='txtPhone3' name='txtPhone3' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("PhoneNo3"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " onblur='checkPhone(this,1)' class='InputNoBorder questext2' style='width:100%' TabIndex='20' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- State, Country, & Fax -------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='1%' class='BorderRight BorderBottom questext2'>&nbsp;State&nbsp;</td>")
            Response.Write("<td noWrap width='40%' class='BorderRight BorderBottom'>")
            Response.Write("<input id='txtState' name='txtState' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("State"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' TabIndex='14'>")
            Response.Write("</td>")
            Response.Write("<td noWrap class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & IIf(CommonFxn.User.ContactType < 1, "<a class='questions' href='javascript:EditGenDef(" & Chr(34) & "185" & Chr(34) & ")'>Country</a>", "Country") & "")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='19%' class='BorderBottom'>")
            Response.Write("<input id='hdText' name='hdText' type='text' maxLength='100' value='" & Replace(dtContDtl.Rows(0).Item("CountryName"), "'", "&#39;") & "' readonly class='InputNoBorder questext2'  style='width:100%' onfocus='javascript:CCode()' />")
            Response.Write("<input type=hidden value='" & dtContDtl.Rows(0).Item("CountryID") & "' name='hdID' id='hdID' > ")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' class='BorderRight BorderBottom'>")
            If intMode <> 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='CountryHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='15'>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td noWrap class='BorderRight BorderBottom questext2'>&nbsp;Fax&nbsp;</td>")
            Response.Write("<td noWrap class='BorderRight BorderBottom'>")
            Response.Write("<input id='txtFax' name='txtFax' type='text' maxLength='50' value='" & Replace(dtContDtl.Rows(0).Item("Fax"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " onblur='checkPhone(this,1)' class='InputNoBorder questext2' style='width:100%' TabIndex='21' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            '================= End - Personal Details ======================================================
            Response.Write("</td></tr>")

            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplayImportantDates()
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ImportantDates")
            '================= Important Dates ============================================================
            Response.Write("<table name='exHdrImportantDates' id='exHdrImportantDates' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ImportantDates" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgImportantDates' id='exImgImportantDates' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ImportantDates' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ImportantDates" & Chr(34) & ")'>")
            Response.Write("Important Dates")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ImportantDates" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exImportantDates' id='exImportantDates' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td noWrap width='1%' class='BorderRight questext2'>&nbsp;Anniversary&nbsp;</td>")
            Response.Write("<td noWrap width='1%' class='BorderRight'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtAnnDate", "hdAnnDate", CommonFxn.DateCheck.DateToString(dtContDtl.Rows(0).Item("DateOfAnniv")), , intMode > 0, False))
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' class='BorderRight questext2'>&nbsp;&nbsp;&nbsp;&nbsp;Birthday&nbsp;</td>")
            Response.Write("<td noWrap width='1%' class='BorderRight'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtBirthDate", "hdBirthDate", CommonFxn.DateCheck.DateToString(dtContDtl.Rows(0).Item("DateOfBirth")), , intMode > 0, False))
            Response.Write("</td>")
            Response.Write("<td noWrap width='96%' align='right' class='NinePX Italic'>")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td></tr>")

            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Important Dates ======================================================
        End Sub
        Public Sub DisplayRemarks()
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Remarks")
            '================= Remarks =============================================================
            Response.Write("<table name='exHdrRemarks' id='exHdrRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgRemarks' id='exImgRemarks' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Remarks' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")'>Remarks")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Remarks" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exRemarks' id='exRemarks' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' style='padding-right:6px;' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<textarea id='txtComments' name='txtComments' rows='5' cols='80' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' TabIndex='24'>" & Replace(Trim(dtContDtl.Rows(0).Item("Remarks")), "'", "&#39;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Remarks =======================================================
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim Qry As String
            Dim blnLoginMade, blnHdrDirty, blnRoleDirty As Boolean

            ' -- Get Form Values to Datatables ---------------------------
            blnHdrDirty = GetFormValuesToDataTables()
            blnRoleDirty = GetContactRoles()
            ' ------------------------------------------------------------

            ' == Save Header Information ==============================================================================

            ' -- Server side Validations ---------------------------------
            Qry = " Select DisplayName from AssoContact" & _
               " Where AssoID='" & strAssoID & "' " & _
               "       And pRowID <> '" & strpRowID & "' and AssoMainID = '" & strAssociateTypeID & "' " & _
               "       And DisplayName='" & Replace(dtContDtl.Rows(0).Item("DisplayName"), "'", "''") & "'"
            Dataset = CommonFxn.GetData(Qry)

            If Dataset.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Display Name already exists for " & Dataset.Tables(0).Rows(0).Item("DisplayName") & " !")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Header Information --------------------------------
            If Trim(strpRowID) = "" Then
                strpRowID = CommonFxn.GenerateNewID("AssoContact")

                'Inserting the Data
                Qry = "Insert into AssoContact ( pRowID, LocID, AssoID, AssoType, AssoMainID, ContType, " & _
                    " ChrVal1, Name, DisplayName, Designation, Department, DeptID, StationAtID, StationAt, DirectNo, Extension, " & _
                    " Email, WebURL, MobileNo, ResiAddress, City, Zip, State, CountryID, " & _
                    " PhoneNo1, PhoneNo2, PhoneNo3, Fax, DateOfBirth, DateOfAnniv, Remarks, " & _
                    " CountryCode, CityCode, recDirty, recEnable, recUser) " & _
                    " Values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strAssoID & "', '" & strAssoType & "', '" & strAssociateTypeID & "', '" & strAddrType & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("CustomerCode"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Name"), "'", "''") & "'," & _
                    " '" & Replace(dtContDtl.Rows(0).Item("DisplayName"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Title"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Department"), "'", "''") & "', " & _
                    " " & IIf(dtContDtl.Rows(0).Item("DeptID") = "", "Null", "'" & dtContDtl.Rows(0).Item("DeptID") & "'") & ", " & _
                    " " & IIf(dtContDtl.Rows(0).Item("OfficeID") = "", "Null", "'" & dtContDtl.Rows(0).Item("OfficeID") & "'") & ", " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Office"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("DirectNo"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Extension"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Email"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("WebURL"), "'", "''") & "'," & _
                    " '" & Replace(dtContDtl.Rows(0).Item("MobileNo"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Address"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("City"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Zip"), "'", "''") & "'," & _
                    " '" & Replace(dtContDtl.Rows(0).Item("State"), "'", "''") & "'," & _
                    " " & IIf(dtContDtl.Rows(0).Item("CountryID") = "", "Null", "'" & dtContDtl.Rows(0).Item("CountryID") & "'") & ", " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("PhoneNo1"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("PhoneNo2"), "'", "''") & "'," & _
                    " '" & Replace(dtContDtl.Rows(0).Item("PhoneNo3"), "'", "''") & "', " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Fax"), "'", "''") & "'," & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtContDtl.Rows(0).Item("DateOfBirth"))) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtContDtl.Rows(0).Item("DateOfAnniv"))) & ", " & _
                    " '" & Replace(dtContDtl.Rows(0).Item("Remarks"), "'", "''") & "'," & _
                    " '" & Trim(dtContDtl.Rows(0).Item("CountryCode")) & "', " & _
                    " '" & Trim(dtContDtl.Rows(0).Item("CityCode")) & "', " & _
                    " 1, " & Val(dtContDtl.Rows(0).Item("recenable")) & ", '" & CommonFxn.User.ID & "' ) "
                If CommonFxn.ExecuteQuery(Qry, strpRowID, "Insertion of Contact information", strProfile & "Profile") < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert the header record!")
                    Exit Sub
                End If
            ElseIf blnHdrDirty Then
                Qry = " Update AssoContact set ChrVal1 = '" & Replace(dtContDtl.Rows(0).Item("CustomerCode"), "'", "''") & "', " & _
                    " Name = '" & Replace(dtContDtl.Rows(0).Item("Name"), "'", "''") & "'," & _
                    " DisplayName = '" & Replace(dtContDtl.Rows(0).Item("DisplayName"), "'", "''") & "', " & _
                    " Designation = '" & Replace(dtContDtl.Rows(0).Item("Title"), "'", "''") & "', " & _
                    " Department = '" & Replace(dtContDtl.Rows(0).Item("Department"), "'", "''") & "', " & _
                    " DeptID = " & IIf(dtContDtl.Rows(0).Item("DeptID") = "", "Null", "'" & dtContDtl.Rows(0).Item("DeptID") & "'") & ", " & _
                    " StationAtID = " & IIf(dtContDtl.Rows(0).Item("OfficeID") = "", "Null", "'" & dtContDtl.Rows(0).Item("OfficeID") & "'") & ", " & _
                    " StationAt = '" & Replace(dtContDtl.Rows(0).Item("Office"), "'", "''") & "', " & _
                    " DirectNo = '" & Replace(dtContDtl.Rows(0).Item("DirectNo"), "'", "''") & "', " & _
                    " Extension = '" & Replace(dtContDtl.Rows(0).Item("Extension"), "'", "''") & "', " & _
                    " Email = '" & Replace(dtContDtl.Rows(0).Item("Email"), "'", "''") & "', " & _
                    " WebURL = '" & Replace(dtContDtl.Rows(0).Item("WebURL"), "'", "''") & "'," & _
                    " MobileNo = '" & Replace(dtContDtl.Rows(0).Item("MobileNo"), "'", "''") & "', " & _
                    " ResiAddress = '" & Replace(dtContDtl.Rows(0).Item("Address"), "'", "''") & "', " & _
                    " City = '" & Replace(dtContDtl.Rows(0).Item("City"), "'", "''") & "', " & _
                    " Zip = '" & Replace(dtContDtl.Rows(0).Item("Zip"), "'", "''") & "'," & _
                    " State = '" & Replace(dtContDtl.Rows(0).Item("State"), "'", "''") & "'," & _
                    " CountryID = " & IIf(dtContDtl.Rows(0).Item("CountryID") = "", "Null", "'" & dtContDtl.Rows(0).Item("CountryID") & "'") & ", " & _
                    " PhoneNo1 = '" & Replace(dtContDtl.Rows(0).Item("PhoneNo1"), "'", "''") & "', " & _
                    " PhoneNo2 = '" & Replace(dtContDtl.Rows(0).Item("PhoneNo2"), "'", "''") & "'," & _
                    " PhoneNo3 = '" & Replace(dtContDtl.Rows(0).Item("PhoneNo3"), "'", "''") & "', " & _
                    " Fax = '" & Replace(dtContDtl.Rows(0).Item("Fax"), "'", "''") & "'," & _
                    " DateOfBirth = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtContDtl.Rows(0).Item("DateOfBirth"))) & ", " & _
                    " DateOfAnniv = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtContDtl.Rows(0).Item("DateOfAnniv"))) & ", " & _
                    " Remarks = '" & Replace(dtContDtl.Rows(0).Item("Remarks"), "'", "''") & "'," & _
                    " CountryCode = '" & Trim(dtContDtl.Rows(0).Item("CountryCode")) & "', " & _
                    " CityCode = '" & Trim(dtContDtl.Rows(0).Item("CityCode")) & "', " & _
                    " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "', " & _
                    " recEnable=" & Val(dtContDtl.Rows(0).Item("recenable")) & " " & _
                    " Where pRowID='" & strpRowID & "' And AssoID='" & strAssoID & "' "
                If CommonFxn.ExecuteQuery(Qry, strpRowID, "Updation of Contact information", strProfile & "Profile") < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update the header record!")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' -- Create User ID ------------------------------------------
            blnLoginMade = False
            If Trim(dtContDtl.Rows(0).Item("LoginID")) = "" And Trim(dtContDtl.Rows(0).Item("LoginName")) <> "" Then
                If Not CreateUser(dtContDtl.Rows(0)) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not create Login ID!")
                    Exit Sub
                Else : blnLoginMade = True
                End If
            End If
            ' ------------------------------------------------------------

            ' -- Disable User --------------------------------------------
            If Val(dtContDtl.Rows(0).Item("recEnable")) = 0 And Trim(dtContDtl.Rows(0).Item("LoginID")) <> "" Then
                If Not CommonFxn.User.DeactivateUser(Trim(dtContDtl.Rows(0).Item("LoginID"))) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not deactivate user record!")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' -- Save Roles & Responsibilities----------------------------
            If blnRoleDirty Then
                If Not SaveContactRoles() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Save Contact's roles & responsibilites!")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            ' ===========================================================================================================
            If blnLoginMade Then
                ErrorCode2Msg("Password is set to '" & Mid(LCase(Trim(dtContDtl.Rows(0).Item("LoginName"))), 1, 1) & "'.")
            Else
                intAction = 30
                ErrorCode2Msg("")
            End If
            LoadData()
        End Sub

        Public Function CreateUser(ByVal drUser As DataRow) As Boolean
            Dim Qry, strUserID, strLoginName, strPassword As String

            strLoginName = LCase(Trim(drUser.Item("LoginName")))
            strPassword = CommonFxn.EncrypStr(strLoginName, Mid(strLoginName, 1, 1), 50)
            strLoginName = CommonFxn.EncrypStr("", strLoginName, 50)

            strUserID = CommonFxn.GenerateNewID("UserMaster", "pUserID")

            Qry = "Insert into UserMaster ( pUserID, LocID, LoginName, Password, fContactID, fCommunityID, " & _
                " UserName, Desg, Address, City, Zip, State, CountryID, PhoneNo1, PhoneNo2, PhoneNo3, Fax, Email, WebUrl, " & _
                " BirthDt, AnniversaryDt, PageSize, DateFormat, AlertLevel, ShowToolTip, " & _
                " IsAdmin, ReportOnly, LeaseTill, PwdExpiryDate, GraceLogin, recUser ) " & _
                " Values ('" & strUserID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Replace(strLoginName, "'", "''") & "', '" & Replace(strPassword, "'", "''") & "', " & _
                " '" & strAssoID & "', '" & strpRowID & "', " & _
                " '" & Replace(drUser.Item("Name"), "'", "''") & "'," & _
                " '" & Replace(drUser.Item("Title"), "'", "''") & "', " & _
                " '" & Replace(drUser.Item("Address"), "'", "''") & "', " & _
                " '" & Replace(drUser.Item("City"), "'", "''") & "', " & _
                " '" & Replace(drUser.Item("Zip"), "'", "''") & "'," & _
                " '" & Replace(drUser.Item("State"), "'", "''") & "'," & _
                " " & IIf(drUser.Item("CountryID") = "", "Null", "'" & drUser.Item("CountryID") & "'") & ", " & _
                " '" & Replace(drUser.Item("DirectNo"), "'", "''") & IIf(Trim(drUser.Item("Extension")) = "", "", "x" & Replace(drUser.Item("Extension"), "'", "''")) & "', " & _
                " '" & Replace(drUser.Item("MobileNo"), "'", "''") & "'," & _
                " '" & Replace(drUser.Item("PhoneNo1"), "'", "''") & "'," & _
                " '" & Replace(drUser.Item("Fax"), "'", "''") & "'," & _
                " '" & Replace(drUser.Item("Email"), "'", "''") & "', " & _
                " '" & Replace(drUser.Item("WebURL"), "'", "''") & "', " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drUser.Item("DateOfBirth"))) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drUser.Item("DateOfAnniv"))) & ", " & _
                " " & CommonFxn.Company.Company.Item("PageSize") & ", " & _
                " " & CommonFxn.Company.Company.Item("DateFormat") & ", " & _
                " " & CommonFxn.Company.Company.Item("AlertLevel") & ", " & _
                " " & CommonFxn.Company.Company.Item("ShowToolTip") & ", " & _
                " " & _
                " 0, 0, null, " & IIf(CommonFxn.Company.Company.Item("PwdExpiryDays") > 0, "getdate()", "null") & ", 0, " & _
                " '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            Return True
        End Function
        Private Function GetFormValuesToDataTables() As Boolean
            Dim arrCountryID(), arrCityID() As String
            Dim strContact As String

            strContact = ""
            Dim blnAddrDirty As Boolean

            '-------------------------------------------------------------
            arrCountryID = Split(Trim(Request("hdID")), "|")
            arrCityID = Split(Trim(Request("hdCityID")), "|")
            '-------------------------------------------------------------

            ' -- Get Header Information ----------------------------------
            blnAddrDirty = GetOneValuesToOneField("CustomerCode", Trim(Request("txtCustomerCode")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Name", Trim(Request("txtName")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("DisplayName", Trim(Request("txtDispName")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Title", Trim(Request("txtTitle")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Department", Trim(Request("txtDept")), blnAddrDirty)
            'blnAddrDirty = GetOneValuesToOneField("DeptID", Trim(Request("hdDID")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("OfficeID", Trim(Request("hdOID")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Office", Trim(Request("txtOffice")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("DirectNo", Trim(Request("txtDirectNo")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Extension", Trim(Request("txtExtNo")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("MobileNo", Trim(Request("txtMobile")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Email", Trim(Request("txtMail")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Weburl", Trim(Request("txtUrl")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Address", Trim(Request("txtAddress")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("PhoneNo1", Trim(Request("txtPhone1")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("PhoneNo2", Trim(Request("txtPhone2")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("City", Trim(Request("txtCity")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("State", Trim(Request("txtState")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("PhoneNo3", Trim(Request("txtPhone3")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Zip", Trim(Request("txtZip")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("CityCode", Trim(Request("txtCityCode")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("CountryCode", Trim(Request("txtCCode")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("CountryID", Trim(arrCountryID(0)), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("CountryName", Trim(Request("hdText")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Fax", Trim(Request("txtFax")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtContDtl.Rows(0), "DateOfAnniv", Trim(Request("txtAnnDate")), blnAddrDirty, "D")
            blnAddrDirty = FrontObject.SetValueToDataRow(dtContDtl.Rows(0), "DateOfBirth", Trim(Request("txtBirthDate")), blnAddrDirty, "D")
            blnAddrDirty = GetOneValuesToOneField("Remarks", Trim(Request("txtComments")), blnAddrDirty)

            blnAddrDirty = GetOneValuesToOneField("recEnable", Val(Request("chkContrecEnable")), blnAddrDirty)


            If Trim(dtContDtl.Rows(0).Item("LoginID")) = "" Then
                GetOneValuesToOneField("LoginName", Trim(Request("txtNewLoginName")), False)
            End If

            'blnAddrDirty = GetOneValuesToOneField("DeptID", cboDept.SelectedValue, blnAddrDirty)
            GetFormValuesToDataTables = blnAddrDirty
            ' --------------------------------------------------------------------
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtContDtl.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtContDtl.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtContDtl.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtContDtl.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtContDtl.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtContDtl.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtContDtl.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dtContDtl.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtContDtl.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Roles & Responsibility Details "
        Private Function SaveContactRoles() As Boolean
            Dim i As Integer
            Dim Qry As String

            For i = 0 To dtContRoles.Rows.Count - 1
                If Val(dtContRoles.Rows(i).Item("recDirty")) = 1 _
                        And Trim(dtContRoles.Rows(i).Item("RoleID")) <> "" _
                        And (dtDept.Rows.Count < 1 Or Trim(dtContRoles.Rows(i).Item("AssoDeptID")) <> "") Then
                    Qry = " Select acr.RoleID, ISNULL(acr.AssoDeptID,'') As AssoDeptID " & _
                        " From AssoContactRoles acr " & _
                        " Where acr.AssoID = '" & strAssoID & "' " & _
                        "       And acr.AssoContactID = '" & Trim(dtContDtl.Rows(0).Item("pRowID")) & "' " & _
                        "       And acr.RoleID = '" & Trim(dtContRoles.Rows(i).Item("RoleID")) & "' " & _
                        "       And acr.AssoDeptID " & IIf(Trim(dtContRoles.Rows(i).Item("AssoDeptID")) = "", "is null", "='" & Trim(dtContRoles.Rows(i).Item("AssoDeptID")) & "'") & " "
                    Dataset = CommonFxn.GetData(Qry)
                    If Dataset.Tables(0).Rows.Count < 1 Then
                        If Val(dtContRoles.Rows(i).Item("IsSelected")) = 1 Then
                            Qry = "Insert into AssoContactRoles (AssoID, AssoContactID, AssoDeptID, RoleID, recDirty, recEnable, recUser) " & _
                                " Values ('" & strAssoID & "', '" & Trim(dtContDtl.Rows(0).Item("pRowID")) & "', " & _
                                " " & IIf(Trim(dtContRoles.Rows(i).Item("AssoDeptID")) = "", "null", "'" & Trim(dtContRoles.Rows(i).Item("AssoDeptID")) & "'") & ", " & _
                                " '" & Trim(dtContRoles.Rows(i).Item("RoleID")) & "', " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                        End If
                    Else
                        If Val(dtContRoles.Rows(i).Item("IsSelected")) < 1 Then
                            Qry = "Delete AssoContactRoles" & _
                                " Where AssoID = '" & strAssoID & "' " & _
                                "       And AssoContactID = '" & Trim(dtContDtl.Rows(0).Item("pRowID")) & "' " & _
                                "       And RoleID = '" & Trim(dtContRoles.Rows(i).Item("RoleID")) & "' " & _
                                "       And AssoDeptID " & IIf(Trim(dtContRoles.Rows(i).Item("AssoDeptID")) = "", "is null", "='" & Trim(dtContRoles.Rows(i).Item("AssoDeptID")) & "'") & " "
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetContactRoles() As Boolean
            Dim drRoleDetail(), drRoleNew As DataRow
            Dim arrRole(), arrRowRole() As String
            Dim intCount As Integer

            If Trim(Request("hdSaveAssoRoles")) = "" Then Return False

            arrRowRole = Split(Request("hdSaveAssoRoles"), "|")
            If IsNothing(arrRowRole) Then Return False

            For intCount = 0 To arrRowRole.Length - 1
                arrRole = Split(arrRowRole(intCount), "~")
                If arrRole.Length < 3 Then ReDim Preserve arrRowRole(2)
                drRoleDetail = dtContRoles.Select("RoleID='" & Trim(arrRole(0)) & "' And AssoDeptID='" & Trim(arrRole(1)) & "'")

                If drRoleDetail.Length < 1 Then
                    drRoleNew = dtContRoles.NewRow()
                    drRoleNew.Item("RoleID") = Trim(arrRole(0))
                    drRoleNew.Item("AssoDeptID") = Trim(arrRole(1))
                    drRoleNew.Item("IsSelected") = Val(arrRole(2))
                    drRoleNew.Item("recDirty") = 1
                    dtContRoles.Rows.Add(drRoleNew)
                    GetContactRoles = True
                Else
                    If drRoleDetail(0).Item("IsSelected") <> Val(arrRole(2)) Then
                        drRoleDetail(0).Item("IsSelected") = Val(arrRole(2))
                        drRoleDetail(0).Item("recDirty") = 1
                        GetContactRoles = True
                    End If
                End If
            Next

        End Function
#End Region

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ContactDetail,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('ASSOCONTACT', ContactDetail, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '------------------------------------------------------------------------

            '' ---- Open Office Help ------------------------------------------------
            sbScript.Append("function OfficeHelp() {" & vbNewLine)
            sbScript.Append("var sSearchOn = " & Chr(34) & "AssoID='" & Trim(strAssoID) & "' AND AssoMainID='" & Trim(strAssociateTypeID) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("jsOpenHelp('11','txtOffice','hdOID','', sSearchOn, -1, 1, '');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------

            '' ----------------------------------------------------------------------

            '' ---- Validate Selection ----------------------------------------------

            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
