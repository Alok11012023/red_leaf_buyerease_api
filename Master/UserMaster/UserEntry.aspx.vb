Namespace BuyerEaseBH
    Partial Class UserEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset, dsAssoInfo As DataSet
        Public dtAddrDtl, dtOption, dtCo, dtFormConfig As New DataTable
        Public strOptionID, strUserID, strContactID As String
        Public strAuditLog As String
        Public intUserType, intMode, intErrorCode, intAction, intDtFormat, intTotalLicensesBought, intTotalLicensesUsed As Integer
        Public blnOffLineInspectionEnable As Boolean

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

#Region " Page Load And Pre Render"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(UserEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            Dim strHid, arrHid() As String

            strOptionID = Trim(Request("OptionID"))
            strUserID = Trim(Request("UserID"))
            intUserType = Val(Request("UserType"))
            strContactID = Trim(Request("ContactID"))
            intMode = Val(Request("Mode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            strHid = Request("hidsub")
            If strHid <> "" Then
                arrHid = Split(strHid, ",")
                If arrHid.Length < 5 Then ReDim Preserve arrHid(4)
                strUserID = Trim(arrHid(0))           ' User ID
                intUserType = Val(arrHid(1))        ' Asso ID
                strContactID = Trim(arrHid(2))        ' Contact ID
                intMode = Val(arrHid(3))
            End If

            If Trim(CommonFxn.User.ContactID) <> "" Then
                strContactID = CommonFxn.User.ContactID
                strUserID = CommonFxn.User.ID
            End If

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            If CommonFxn.User.UserPreferences.Item("PasswordExpired") = 1 Then
                ErrorCode2Msg(Format(CommonFxn.User.UserPreferences.Item("GraceLoginConsumed"), "#") _
                    & " of " & CommonFxn.Company.Company.Item("GraceLogin") _
                    & " tries - Please Change the password, which is expired.")
            End If

            Me.Title = "User Profile"
            btnUpdate.Attributes.Add("onclick", " return submitMe()")
            BtnCopy.Attributes.Add("onclick", " return submitMe()")
        End Sub

        Protected Sub Page_PreRender(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.PreRender
            dtFormConfig = FrontObject.GetFormConfig("UserEntry")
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

#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strSql As String
            Dim drow As DataRow

            ' == Get User License Information ======================================
            intTotalLicensesBought = CommonFxn.User.LoadLicenseAllocated(intUserType)
            intTotalLicensesUsed = CommonFxn.User.LoadLicenseConsumed(intUserType)
            ' ======================================================================

            ' == Off Line Inspection Enable By DK(02MAR15)==========================
            blnOffLineInspectionEnable = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~68")) > 0 AndAlso CommonFxn.GetOption("301021030")
            ' ======================================================================

            ' ==== Get User Details ================================================
            strSql = " Select um.pUserID, um.LoginName, um.Password, um.IsAdmin, um.LocalOnly, " & _
                " um.recEnable, um.LeaseTill, ISNULL(DateDiff(d,um.LeaseTill,getdate()),0) As IsLeaseExpired, " & _
                " um.PageSize, um.DateFormat, um.AlertLevel, um.ReportOnly, um.ShowToolTip, um.ReportSelection, " & _
                " ISNULL(um.DashboardOptionID,'') As DashboardOptionID, " & _
                " ISNULL(um.BaseLanguage,'') As BaseLanguage, ISNULL(um.SecondLanguage,'') As SecondLanguage, " & _
                " um.BirthDt, um.AnniversaryDt, um.JoiningDt, um.LeavingDt, " & _
                " um.UserName, um.Desg, um.Address, um.City, um.Zip, um.State, ISNULL(um.CountryID,'') As CountryID, " & _
                " ISNULL(GdC.Maindescr,'') as Country, " & _
                " um.PhoneNo1, um.PhoneNo2, um.Fax, um.Email, um.WebUrl, " & _
                " ISNULL(um.fContactID, '') as fContactID, ISNULL(ah.DisplayName,'') As ContactName, " & _
                " ISNULL(um.fCommunityID, '') as fAssoContactID, " & _
                " ISNULL(Convert(int,ah.AssociateTypeID),0) As ContactType, " & _
                " ISNULL(sys.SubDescr,'') as ContactTypeName, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",um.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",um.recAddDt) recAddDt, ISNULL(ul.UserName,'') As recUserName ," & _
                " Isnull(um.EmpCode,'') as EmpCode, Isnull(um.PanNo,'')as PanNo, " & _
                " Isnull(um.AttachmentName,'') as ImageName, Isnull(um.AttachmentExt,'') as ImageExtn,Isnull(um.IsOffLineInspection,0) as IsOffLineInspection,Isnull(um.OffLineInspectionStaticIP,'') as OffLineInspectionStaticIP,Isnull(um.OffLineInspectionMACID,'') as OffLineInspectionMACID " & _
                " From UserMaster um " & _
                " Left Join gdCountry gdC On gdC.pGenRowID = um.CountryID " & _
                " Left Join AssoHeader ah on ah.pRowID = um.fContactID " & _
                " Left Join sysdata22 sys on sys.GenID='31' And sys.MainID = '10' And sys.SubID = ah.AssociateTypeID " & _
                " Left outer join UserMaster ul On ul.pUserID = um.recUser " & _
                " Where um.pUserID = '" & strUserID & "' "
            Dataset = CommonFxn.GetData(strSql)
            dtAddrDtl = Dataset.Tables(0)
            ' ======================================================================

            If Dataset.Tables(0).Rows.Count < 1 Then        ' Add Mode
                intMode = 1
                strUserID = ""
                drow = dtAddrDtl.NewRow()
                drow.Item("pUserID") = strUserID
                drow.Item("LoginName") = ""
                drow.Item("Password") = ""
                drow.Item("IsAdmin") = 0
                drow.Item("LocalOnly") = 0
                drow.Item("recEnable") = 1
                drow.Item("UserName") = ""
                drow.Item("Desg") = ""
                drow.Item("Address") = ""
                drow.Item("City") = ""
                drow.Item("Zip") = ""
                drow.Item("State") = ""
                drow.Item("CountryID") = ""
                drow.Item("Country") = ""
                drow.Item("PhoneNo1") = ""
                drow.Item("PhoneNo2") = ""
                drow.Item("Fax") = ""
                drow.Item("Email") = ""
                drow.Item("WebURL") = ""

                drow.Item("ContactType") = intUserType
                drow.Item("ContactTypeName") = IIf(intUserType = 21, "Liasion Agency", IIf(intUserType = 2, "Vendor", IIf(intUserType = 1, "Customer", "")))
                drow.Item("fContactID") = strContactID
                drow.Item("ContactName") = ""
                drow.Item("fAssoContactID") = ""

                drow.Item("BirthDt") = DBNull.Value
                drow.Item("AnniversaryDt") = DBNull.Value
                drow.Item("JoiningDt") = DBNull.Value
                drow.Item("LeavingDt") = DBNull.Value
                drow.Item("LeaseTill") = DBNull.Value
                drow.Item("IsLeaseExpired") = 0


                drow.Item("recDt") = Format(Now, "dd/MMM/yyyy")
                drow.Item("recAddDt") = Format(Now, "dd/MMM/yyyy")
                drow.Item("recUserName") = CommonFxn.User.Name
                drow.Item("PageSize") = CommonFxn.Company.Company.Item("PageSize")
                drow.Item("DateFormat") = CommonFxn.Company.Company.Item("DateFormat")
                drow.Item("AlertLevel") = CommonFxn.Company.Company.Item("AlertLevel")
                drow.Item("ShowToolTip") = CommonFxn.Company.Company.Item("ShowToolTip")
                drow.Item("ReportSelection") = CommonFxn.Company.Company.Item("ReportSelection")
                drow.Item("DashboardOptionID") = CommonFxn.Company.Company.Item("DashboardOptionID")
                drow.Item("BaseLanguage") = CommonFxn.Company.Company.Item("BaseLanguage")
                drow.Item("SecondLanguage") = CommonFxn.Company.Company.Item("SecondLanguage")
                drow.Item("ReportOnly") = 0

                drow.Item("EmpCode") = ""
                drow.Item("PanNo") = ""
                drow.Item("ImageName") = ""
                drow.Item("ImageExtn") = ""
                drow.Item("IsOffLineInspection") = 0
                drow.Item("OffLineInspectionStaticIP") = ""
                drow.Item("OffLineInspectionMACID") = ""
                dtAddrDtl.Rows.Add(drow)
            Else
                intMode = 0
                intUserType = dtAddrDtl.Rows(0).Item("ContactType")
                dtAddrDtl.Rows(0).Item("LoginName") = Trim(CommonFxn.DecrypStr("", dtAddrDtl.Rows(0).Item("LoginName"), 50))
                dtAddrDtl.Rows(0).Item("Password") = Trim(CommonFxn.DecrypStr(dtAddrDtl.Rows(0).Item("LoginName"), dtAddrDtl.Rows(0).Item("Password"), 50))
                If Trim(CommonFxn.User.ContactID) <> "" Then
                    If dtAddrDtl.Rows(0).Item("fContactID") <> CommonFxn.User.ContactID Then Return False
                End If
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtAddrDtl.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtAddrDtl.Rows(0).Item("recAddDt") < dtAddrDtl.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtAddrDtl.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtAddrDtl.Rows(0).Item("recUserName"))
            End If
            ' ======================================================================

            If intMode = 1 Then
                If Trim(CommonFxn.User.ContactID) <> "" _
                        Or Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") _
                        Or CommonFxn.User.ContactType > 0 _
                        Or (intTotalLicensesUsed >= intTotalLicensesBought And intTotalLicensesBought > 0) Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
                If intMode = 0 And dtAddrDtl.Rows(0).Item("pUserID") = CommonFxn.User.ID Then intMode = 3
            End If

            If Not Page.IsPostBack Then
                FrontObject.FillDropDown(cboDateFormat, "dd/MM/yyyy~1|MM/dd/yyyy~2")
                FrontObject.FillDropDown(cboAlertLevel, "Purchase Order~1|Item (SKU)~2|Order Line (PO+Item)~0")
                FrontObject.FillDropDown(cboShowToolTip, "Show~1|Hide~0")
                FrontObject.FillDropDown(cboReportSelection, "Report~0|Selection Criteria~1")
                FrontObject.FillOptionList(cboDashboardOptionID, "", "o.IsCandidate = 1", "[BuyerEase Dashboard]")
                FrontObject.FillListGenDef(cboBaseLanguage, "387", "", "[English]")
                FrontObject.FillListGenDef(cboSecondLanguage, "387", "", "[English]")

                FrontObject.FindDropDown(cboDateFormat, IIf(dtAddrDtl.Rows(0).Item("DateFormat") = 2, 2, 1))
                FrontObject.FindDropDown(cboAlertLevel, dtAddrDtl.Rows(0).Item("AlertLevel"))
                FrontObject.FindDropDown(cboShowToolTip, dtAddrDtl.Rows(0).Item("ShowToolTip"))
                FrontObject.FindDropDown(cboReportSelection, dtAddrDtl.Rows(0).Item("ReportSelection"))
                FrontObject.FindDropDown(cboDashboardOptionID, Trim(dtAddrDtl.Rows(0).Item("DashboardOptionID")))
                FrontObject.FindDropDown(cboBaseLanguage, Trim(dtAddrDtl.Rows(0).Item("BaseLanguage")))
                FrontObject.FindDropDown(cboSecondLanguage, Trim(dtAddrDtl.Rows(0).Item("SecondLanguage")))
                FrontObject.FindDropDown(cboOffLineInspection, Trim(dtAddrDtl.Rows(0).Item("IsOffLineInspection")))

                If intUserType > 0 Then ' Vendor Contact
                    FrontObject.FillDropDown(cboAssoContact, LoadContact(intUserType, Trim(dtAddrDtl.Rows(0).Item("fContactID")), Trim(dtAddrDtl.Rows(0).Item("fAssoContactID")), "[Any Contact]"))
                    FrontObject.FindDropDown(cboAssoContact, dtAddrDtl.Rows(0).Item("fAssoContactID"))
                End If
            End If
            ' ======================================================================


            '-----------------------------------------------------------------------
            cboOffLineInspection.Enabled = intMode > 0
            cboDateFormat.Enabled = intMode > 0
            cboAlertLevel.Enabled = intMode > 0
            cboShowToolTip.Enabled = intMode > 0
            cboReportSelection.Enabled = intMode > 0
            cboDashboardOptionID.Enabled = intMode > 0 And cboDashboardOptionID.Items.Count > 1
            cboBaseLanguage.Enabled = intMode > 0 AndAlso cboBaseLanguage.Items.Count > 1
            cboSecondLanguage.Enabled = intMode > 0 AndAlso cboSecondLanguage.Items.Count > 1
            cboAssoContact.Visible = intMode > 0 And intMode < 3
            btnUpdate.Visible = intMode > 0
            BtnCopy.Visible = intMode = 2 _
                And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") _
                And CommonFxn.User.ContactType = 0 _
                And (intTotalLicensesUsed < intTotalLicensesBought Or intTotalLicensesBought = 0)
            ' ======================================================================
            Return True
        End Function
        Public Function LoadContact(ByVal intAssoType As Integer, ByVal strAssoID As String, Optional ByVal strIncludeContact As String = "", Optional ByVal strNoneItem As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet
            strQry = " Select pRowID as recID, DisplayName as recDs, 1 as recType " & _
                " From AssoContact " & _
                " Where AssoMainID = '" & Format(intAssoType, "00") & "' And AssoID  = '" & Trim(strAssoID) & "' "
            If strIncludeContact <> "" Then
                strQry &= " And ( recEnable=1 Or pRowID='" & Trim(strIncludeContact) & "') "
            Else
                strQry &= " And ( recEnable=1) "
            End If

            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '' As recID, '" & Trim(strNoneItem) & "' As recDs, 0 as recType "
            End If
            strQry &= " Order By recType, recDs "
            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetComboValue(ByVal strAssoType As String, ByVal strAssoID As String, Optional ByVal strIncludeContact As String = "", Optional ByVal strNoneItem As String = "") As String
            Dim strReturnString As String
            Dim i As Integer
            Dim dt As DataTable

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            dt = LoadContact(strAssoType, strAssoID, strIncludeContact, strNoneItem)
            If dt.Rows.Count < 1 Then Return ""

            strReturnString = ""
            For i = 0 To dt.Rows.Count - 1
                strReturnString &= IIf(Trim(strReturnString) <> "", "|", "") _
                    & Trim(dt.Rows(i).Item("recDs")) & "~" & Trim(dt.Rows(i).Item("recID"))
            Next
            Return strReturnString
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim Qry, strLoginName, strPassword As String
            Dim blnHdrDirty As Boolean
            Dim blnImageDirty As Boolean
            Dim strFile, strFileName, xtr() As String

            ' -- Get File Name -----------------------------------
            strFile = inpfileup.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))
            If Trim(strFileName) = "" Then
                blnImageDirty = False
            Else : blnImageDirty = True
            End If

            ' -- Get Form Values to Datatables ---------------------------
            blnHdrDirty = GetFormValuesToDataTables()
            ' ------------------------------------------------------------

            If Not blnHdrDirty And Trim(strUserID) <> "" And Not blnImageDirty Then Exit Sub

            If blnHdrDirty Then
                ' == Save Header Information ==============================================================================
                strLoginName = CommonFxn.EncrypStr("", LCase(dtAddrDtl.Rows(0).Item("LoginName")), 50)
                strPassword = CommonFxn.EncrypStr(strLoginName, LCase(dtAddrDtl.Rows(0).Item("Password")), 50)

                ' -- Server side Validations ---------------------------------
                Qry = " Select UserName from UserMaster " & _
                   " Where pUserID <> '" & Trim(strUserID) & "' " & _
                   "    And LoginName = '" & Replace(strLoginName, "'", "''") & "' "
                Dataset = CommonFxn.GetData(Qry)
                If Dataset.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Login Name already in user! Please choose another Name.")
                    Exit Sub
                End If
                ' ------------------------------------------------------------

                ' -- Save DataTable to Database ------------------------------
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If

                ' -- Save Header Information --------------------------------
                If Trim(strUserID) = "" Then
                    strUserID = CommonFxn.GenerateNewID("UserMaster", "pUserID")

                    'Inserting the Data
                    Qry = "INSERT INTO UserMaster (pUserID, LocID, LoginName, Password, IsAdmin, LocalOnly, recEnable, " & _
                        " PageSize, DateFormat, AlertLevel, ReportOnly, ShowToolTip, ReportSelection, DashboardOptionID, BaseLanguage, SecondLanguage, " & _
                        " UserName, Desg, Address, City, Zip, State, CountryID, PhoneNo1, PhoneNo2, Fax, Email, WebUrl, EmpCode, PanNo, " & _
                        " fContactID, fCommunityID, BirthDt, AnniversaryDt, JoiningDt, LeavingDt, " & _
                        " LeaseTill, PwdExpiryDate, GraceLogin, UserType,  " & _
                        " LastLogin, CurLogin, recDt, recAddDt, recDirty, recUser,IsOffLineInspection ) " & _
                        " Values ('" & strUserID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(strLoginName, "'", "''") & "', " & _
                        " '" & Replace(strPassword, "'", "''") & "', " & _
                        " " & dtAddrDtl.Rows(0).Item("IsAdmin") & ", " & _
                        " " & dtAddrDtl.Rows(0).Item("LocalOnly") & ", " & _
                        " " & dtAddrDtl.Rows(0).Item("recEnable") & ", " & _
                        " " & dtAddrDtl.Rows(0).Item("PageSize") & ", " & _
                        " " & dtAddrDtl.Rows(0).Item("DateFormat") & ", " & _
                        " " & dtAddrDtl.Rows(0).Item("AlertLevel") & ", " & _
                        " " & dtAddrDtl.Rows(0).Item("ReportOnly") & ", " & _
                        " " & dtAddrDtl.Rows(0).Item("ShowToolTip") & ", " & _
                        " " & dtAddrDtl.Rows(0).Item("ReportSelection") & ", " & _
                        " " & IIf(Trim(dtAddrDtl.Rows(0).Item("DashboardOptionID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("DashboardOptionID")) & "'") & ", " & _
                        " " & IIf(Trim(dtAddrDtl.Rows(0).Item("BaseLanguage")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("BaseLanguage")) & "'") & ", " & _
                        " " & IIf(Trim(dtAddrDtl.Rows(0).Item("SecondLanguage")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("SecondLanguage")) & "'") & ", " & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("UserName"), "'", "''") & "'," & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("Desg"), "'", "''") & "', " & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("Address"), "'", "''") & "', " & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("City"), "'", "''") & "', " & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("Zip"), "'", "''") & "'," & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("State"), "'", "''") & "'," & _
                        " " & IIf(Trim(dtAddrDtl.Rows(0).Item("CountryID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("CountryID")) & "'") & ", " & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo1"), "'", "''") & "', " & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo2"), "'", "''") & "'," & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("Fax"), "'", "''") & "'," & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("Email"), "'", "''") & "', " & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("WebURL"), "'", "''") & "'," & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("EmpCode"), "'", "''") & "'," & _
                        " '" & Replace(dtAddrDtl.Rows(0).Item("PanNo"), "'", "''") & "'," & _
                        " " & IIf(Trim(dtAddrDtl.Rows(0).Item("fContactID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("fContactID")) & "'") & ", " & _
                        " " & IIf(Trim(dtAddrDtl.Rows(0).Item("fAssoContactID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("fAssoContactID")) & "'") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("BirthDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("AnniversaryDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("JoiningDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("LeavingDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("LeaseTill"))) & ", " & _
                        " " & IIf(CommonFxn.Company.Company.Item("PwdExpiryDays") > 0, "getdate()", "null") & ", " & _
                        " 0," & Trim(intUserType) & ",getdate(), getdate(), getdate(), " & _
                        " getdate(), 1, '" & CommonFxn.User.ID & "',  " & _
                        " " & Val(dtAddrDtl.Rows(0).Item("IsOffLineInspection")) & " " & _
                        " ) "
                    If CommonFxn.ExecuteQuery(Qry, strUserID, "Insertion of User information", "UserProfile") < 0 Then
                        strUserID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert User record!")
                        Exit Sub
                    End If
                Else
                    Qry = " Update UserMaster set LoginName ='" & Replace(strLoginName, "'", "''") & "', " & _
                        " IsAdmin = " & dtAddrDtl.Rows(0).Item("IsAdmin") & ", " & _
                        " LocalOnly = " & dtAddrDtl.Rows(0).Item("LocalOnly") & ", " & _
                        " recEnable = " & dtAddrDtl.Rows(0).Item("recEnable") & ", " & _
                        " PageSize = " & dtAddrDtl.Rows(0).Item("PageSize") & ", " & _
                        " DateFormat = " & dtAddrDtl.Rows(0).Item("DateFormat") & ", " & _
                        " AlertLevel = " & dtAddrDtl.Rows(0).Item("AlertLevel") & ", " & _
                        " ReportOnly = " & dtAddrDtl.Rows(0).Item("ReportOnly") & ", " & _
                        " ShowToolTip = " & dtAddrDtl.Rows(0).Item("ShowToolTip") & ", " & _
                        " ReportSelection = " & dtAddrDtl.Rows(0).Item("ReportSelection") & ", " & _
                        " DashboardOptionID = " & IIf(Trim(dtAddrDtl.Rows(0).Item("DashboardOptionID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("DashboardOptionID")) & "'") & ", " & _
                        " BaseLanguage = " & IIf(Trim(dtAddrDtl.Rows(0).Item("BaseLanguage")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("BaseLanguage")) & "'") & ", " & _
                        " SecondLanguage = " & IIf(Trim(dtAddrDtl.Rows(0).Item("SecondLanguage")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("SecondLanguage")) & "'") & ", " & _
                        " UserName = '" & Replace(dtAddrDtl.Rows(0).Item("UserName"), "'", "''") & "'," & _
                        " Desg = '" & Replace(dtAddrDtl.Rows(0).Item("Desg"), "'", "''") & "', " & _
                        " Address = '" & Replace(dtAddrDtl.Rows(0).Item("Address"), "'", "''") & "', " & _
                        " City = '" & Replace(dtAddrDtl.Rows(0).Item("City"), "'", "''") & "', " & _
                        " Zip = '" & Replace(dtAddrDtl.Rows(0).Item("Zip"), "'", "''") & "'," & _
                        " State = '" & Replace(dtAddrDtl.Rows(0).Item("State"), "'", "''") & "'," & _
                        " CountryID = " & IIf(Trim(dtAddrDtl.Rows(0).Item("CountryID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("CountryID")) & "'") & ", " & _
                        " PhoneNo1 = '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo1"), "'", "''") & "', " & _
                        " PhoneNo2 = '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo2"), "'", "''") & "'," & _
                        " Fax = '" & Replace(dtAddrDtl.Rows(0).Item("Fax"), "'", "''") & "'," & _
                        " Email = '" & Replace(dtAddrDtl.Rows(0).Item("Email"), "'", "''") & "', " & _
                        " WebURL = '" & Replace(dtAddrDtl.Rows(0).Item("WebURL"), "'", "''") & "'," & _
                        " EmpCode = '" & Replace(dtAddrDtl.Rows(0).Item("EmpCode"), "'", "''") & "'," & _
                        " PanNo = '" & Replace(dtAddrDtl.Rows(0).Item("PanNo"), "'", "''") & "'," & _
                        " fContactID = " & IIf(Trim(dtAddrDtl.Rows(0).Item("fContactID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("fContactID")) & "'") & ", " & _
                        " fCommunityID = " & IIf(Trim(dtAddrDtl.Rows(0).Item("fAssoContactID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("fAssoContactID")) & "'") & ", " & _
                        " BirthDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("BirthDt"))) & ", " & _
                        " AnniversaryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("AnniversaryDt"))) & ", " & _
                        " JoiningDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("JoiningDt"))) & ", " & _
                        " LeavingDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("LeavingDt"))) & ", " & _
                        " LeaseTill = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAddrDtl.Rows(0).Item("LeaseTill"))) & ", " & _
                        " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "', " & _
                        " IsOffLineInspection = " & Val(dtAddrDtl.Rows(0).Item("IsOffLineInspection")) & " " & _
                        " Where pUserID='" & strUserID & "' "
                    If CommonFxn.ExecuteQuery(Qry, strUserID, "Updation of User information", "UserProfile") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update User record!")
                        Exit Sub
                    End If
                End If
            End If

            If blnImageDirty And Trim(strUserID) <> "" Then
                UpLoadImage()
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
            ' ===========================================================================================================

            ' -- Generate User Rights -----------------------------------------------------------------------------------
            If dtAddrDtl.Rows(0).Item("IsAdmin") = 1 Then CommonFxn.User.AdminUserOptions(strUserID)
            ' -----------------------------------------------------------------------------------------------------------


            intAction = 30
            LoadData()
            ErrorCode2Msg("")
        End Sub

        Private Function UpLoadImage() As Boolean
            Dim strFile, strFileName, xtr(), strQry, strFileExtn As String


            ' -- Get File Name -----------------------------------
            strFile = inpfileup.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then Return True

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' ----------------------------------------------------
            If Not IO.Directory.Exists(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "UserProfile") Then
                IO.Directory.CreateDirectory(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "UserProfile")
            End If

            ' -- Upload File -------------------------------------
            strFileName = strUserID & "." & strFileExtn
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "UserProfile\" & Trim(strFileName)
            On Error GoTo errFlg
            inpfileup.PostedFile.SaveAs(strFile)
            On Error GoTo 0
            ' ----------------------------------------------------

            ' -- Save File Name ----------------------------------
            strQry = " Update UserMaster Set AttachmentName = '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                " AttachmentExt='" & Replace(Trim(strFileExtn), "'", "''") & "', " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pUserID = '" & strUserID & "' "
            If CommonFxn.ExecuteQuery(strQry, strUserID, "Updation of Image", "UserProfile") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not update Image!")
                Exit Function
            End If
            ' ----------------------------------------------------

            Return True
            Exit Function
errFlg:
            Return False
        End Function
        Private Function GetFormValuesToDataTables() As Boolean
            Dim blnAddrDirty As Boolean



            ' -- Get Header Information ----------------------------------
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "LoginName", Trim(Request("txtLoginName")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PageSize", Val(Request("txtPageSize")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "DateFormat", cboDateFormat.SelectedValue, blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "AlertLevel", cboAlertLevel.SelectedValue, blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "ShowToolTip", cboShowToolTip.SelectedValue, blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "ReportSelection", cboReportSelection.SelectedValue, blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "DashboardOptionID", cboDashboardOptionID.SelectedValue, blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "BaseLanguage", cboBaseLanguage.SelectedValue, blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "SecondLanguage", cboSecondLanguage.SelectedValue, blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "UserName", Trim(Request("txtUserName")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Desg", Trim(Request("txtDesg")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Address", Trim(Request("txtAddress")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "City", Trim(Request("txtCity")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Zip", Trim(Request("txtZip")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "State", Trim(Request("txtState")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "CountryID", Trim(Request("hdID")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Country", Trim(Request("hdText")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PhoneNo1", Trim(Request("txtPhone1")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PhoneNo2", Trim(Request("txtPhone2")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Email", Trim(Request("txtMail")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Fax", Trim(Request("txtFax")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Weburl", Trim(Request("txtUrl")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PanNo", Trim(Request("txtPan")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "EmpCode", Trim(Request("txtEmpCode")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "BirthDt", Trim(Request("txtBirthDt")), blnAddrDirty, "D")
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "AnniversaryDt", Trim(Request("txtAnniversaryDt")), blnAddrDirty, "D")
            'If OffLine Insepction Enable
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "IsOffLineInspection", Val(cboOffLineInspection.SelectedValue), blnAddrDirty)

            If intMode > 0 And intMode < 3 Then
                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "recEnable", Val(Request("chkRecEnable")), blnAddrDirty)
                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "IsAdmin", Val(Request("chkIsAdmin")), blnAddrDirty)
                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "LocalOnly", Val(Request("chkLocalOnly")), blnAddrDirty)
                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "ReportOnly", Val(Request("chkReportOnly")), blnAddrDirty)

                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "JoiningDt", Trim(Request("txtJoiningDt")), blnAddrDirty, "D")
                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "LeavingDt", Trim(Request("txtLeavingDt")), blnAddrDirty, "D")
                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "LeaseTill", Trim(Request("txtLeaseTill")), blnAddrDirty, "D")

                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "fContactID", Trim(Request("hdContactID")), blnAddrDirty)
                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "ContactName", Trim(Request("hdContactName")), blnAddrDirty)
                blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "fAssoContactID", Trim(cboAssoContact.SelectedValue), blnAddrDirty)
            End If

            GetFormValuesToDataTables = blnAddrDirty
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
        Protected Sub BtnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnCopy.ServerClick
            Dim strQry, strOriginalUserID As String
            strOriginalUserID = strUserID : strUserID = ""
            btnUpdate_ServerClick(sender, e)
            If lblErrorMsg.Visible Then strUserID = strOriginalUserID : Exit Sub
            If dtAddrDtl.Rows(0).Item("IsAdmin") <> 1 Then
                strQry = "Insert into UserRight (UserID, OptionID, ExtraParam, recUser) " & _
                    " Select '" & strUserID & "' As UserID, OptionID, ExtraParam, " & _
                    " '" & CommonFxn.User.ID & "' From UserRight " & _
                    " Where UserID = '" & strOriginalUserID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not set User Rights!")
                End If
            End If
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            ' ----- Register for AJAX v1 -------------------------------
            sbScript.Append(" <script type='text/jscript' language='javascript' src='ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append(" <script type='text/jscript' language='javascript' src='ajax/BuyerEaseBH.UserEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ---------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('USERENTRY', UserEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----- On Save --------------------------------------------
            sbScript.Append("function submitMe() {	 " & vbNewLine)
            sbScript.Append("   oUserName = GetValueObj('txtUserName'); " & vbNewLine)
            sbScript.Append("   oHdContactName = GetValueObj('hdContactName'); " & vbNewLine)
            sbScript.Append("   oCboAssoContact = GetValueObj('cboAssoContact'); " & vbNewLine)
            sbScript.Append("   if(IsBlank(oUserName.value))  { " & vbNewLine)
            sbScript.Append("       alert('Please specify User Name!'); //' " & vbNewLine)
            sbScript.Append("       oUserName.focus();			 " & vbNewLine)
            sbScript.Append("   return false; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            If intUserType > 0 Then
                sbScript.Append("   if(IsBlank(oHdContactName.value)) {" & vbNewLine)
                sbScript.Append("       alert('Please specify " & IIf(intUserType = 21, "Liasion Agency", IIf(intUserType = 2, "Vendor", "Customer")) & "!');" & vbNewLine)
                sbScript.Append("       oUserName.focus();" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
                sbScript.Append("   if(oCboAssoContact != null) oCboAssoContact.disabled = false;" & vbNewLine)
            End If
            sbScript.Append("   return true; " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ---------------------------------------------------------

            ' ----- Form Validation -----------------------------------
            sbScript.Append("function ContactSelected() {" & vbNewLine)
            sbScript.Append("   var oHdContactName, oHdContactName2, oHdContactID, oCboAssoContact; " & vbNewLine)
            sbScript.Append("   oHdContactName =  GetValueObj('hdContactName');" & vbNewLine)
            sbScript.Append("   oHdContactName2 = GetValueObj('hdContactName2');" & vbNewLine)
            sbScript.Append("   oHdContactID = GetValueObj('hdContactID');" & vbNewLine)
            sbScript.Append("   oCboAssoContact = GetValueObj('" & cboAssoContact.ClientID & "');" & vbNewLine)
            sbScript.Append("       if(IsBlank(oHdContactName2.value)) return;" & vbNewLine)
            sbScript.Append("           oHdContactName.value = oHdContactName2.value;" & vbNewLine)
            sbScript.Append("           oHdContactName2.value = '';" & vbNewLine)
            sbScript.Append("       if(IsBlank(oHdContactID.value)) return;" & vbNewLine)
            sbScript.Append("           var jReturnValue='';" & vbNewLine)
            sbScript.Append("           jReturnValue = UserEntry.GetComboValue(" & intUserType & ", oHdContactID.value, '" & dtAddrDtl.Rows(0).Item("fAssoContactID") & "', '[Not Selected]');" & vbNewLine)
            sbScript.Append("           if(jReturnValue != null); {" & vbNewLine)
            sbScript.Append("               FillComboString(oCboAssoContact, jReturnValue.value, '" & dtAddrDtl.Rows(0).Item("fAssoContactID") & "');" & vbNewLine)
            sbScript.Append("               oCboAssoContact.disabled = oCboAssoContact.length < 2;" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function Name() {" & vbNewLine)
            sbScript.Append("   var oLogin, oUserName;" & vbNewLine)
            sbScript.Append("   oLogin = GetValueObj('txtLoginName');" & vbNewLine)
            sbScript.Append("   oUserName = GetValueObj('txtUserName');" & vbNewLine)
            sbScript.Append("   if(oLogin != null && oUserName != null && IsBlank(oLogin.value)) " & vbNewLine)
            sbScript.Append("       oLogin.value = oUserName.value;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------

            '-------Help form------------------------------------------
            sbScript.Append("function OpenHelp(helpid) {" & vbNewLine)
            sbScript.Append("   switch (helpid) {	" & vbNewLine)
            sbScript.Append("       case 5:       // Country" & vbNewLine)
            sbScript.Append("           window.open('../../helps/HelpForm.aspx?HelpNo=5&TextAlso=T&FieldIndex=-1', 'helpCountry', 'toolbars=no, scrollbars, status=no, width=360, height=400');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       case 230:       // Customer" & vbNewLine)
            sbScript.Append("       case 232:       // Vendor" & vbNewLine)
            sbScript.Append("       case 796:       // Liasion Agency" & vbNewLine)
            sbScript.Append("           window.open('../../helps/HelpForm.aspx?HelpNo='+helpid+'&IdField=hdContactID&TextField=hdContactName2&TextAlso=T&SearchOn=&HelpType=&FieldIndex=-1&MoreCriteria=');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       default:" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("   } // switch " & vbNewLine)
            sbScript.Append("}	" & vbNewLine)
            ' ----------------------------------------------------------

            ' ----- Open Forms -----------------------------------------
            sbScript.Append("function CallForm(jGenID,jRowID, jType) { " & vbNewLine)
            sbScript.Append("   switch (jGenID) { " & vbNewLine)
            sbScript.Append("       case 'ASSO':     // Associate Navigation " & vbNewLine)
            sbScript.Append("               if (IsBlank(jRowID)) { " & vbNewLine)
            sbScript.Append("                       window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID='+jType+'&AssoType=04&AssoID=&Mode=1&Param=1|','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("                   } " & vbNewLine)
            sbScript.Append("               else { " & vbNewLine)
            sbScript.Append("                       window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID='+jType+'&AssoType=04&AssoID='+jRowID+'&Mode=0&Param=1|','_blank','toolbar=no, status=yes, scrollbars'); " & vbNewLine)
            sbScript.Append("                   } " & vbNewLine)
            sbScript.Append("               break; " & vbNewLine)
            sbScript.Append("       case 'ASSOE' :     // Associate Entry " & vbNewLine)
            sbScript.Append("               break; " & vbNewLine)
            sbScript.Append("       default : " & vbNewLine)
            sbScript.Append("               window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx?GenID='+jGenID+'&MainID='+jRowID+'&pRowID=&GenTypeID=05&OptionID=301085000','listCountry','toolbars=no, scrollbars, status=no, width=560, height=400'); " & vbNewLine)
            sbScript.Append("   } // switch " & vbNewLine)
            sbScript.Append("   return; " & vbNewLine)
            sbScript.Append("} " & vbNewLine)

            sbScript.Append(" function PrintProfile() {" & vbNewLine)
            sbScript.Append("   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportViewer.aspx?OptionID=" & strOptionID & "&ParamInfo=" & strUserID & "&rptType=USERPROFILE');" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("function OpenTask() { " & vbNewLine)
            sbScript.Append("   window.open('UserTaskNav.aspx?OptionID=" & strOptionID & "&Mode=" & intMode & "&UserID=" & Trim(strUserID) & "&pRowID=','_blank', 'toolbars=no, scrollbars, status');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function SetPassword() {" & vbNewLine)
            sbScript.Append("   window.open('../../Helps/SetPassword.aspx?OptionID=" & strOptionID & "&Mode=" & intMode & "&UserID=" & Trim(strUserID) & "&UserType=" & Trim(intUserType) & "','_blank','toolbars=no, scrollbars, status');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function SetShortcuts() {" & vbNewLine)
            sbScript.Append("   window.open('ShortcutMenu.aspx?OptionID=301086000&Mode=&UserID=" & Trim(strUserID) & "&OpenMode=0','_blank','');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function UserRights() {" & vbNewLine)
            sbScript.Append("   window.open('UserRight.aspx?UID=" & strUserID & "&Mode=" & intMode & "&OptionID=" & strOptionID & "','_blank','toolbars=no, scrollbars, status');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)


            sbScript.Append("function PushUserRights() {" & vbNewLine)
            sbScript.Append("   window.open('UserRightSaveAs.aspx?UID=" & strUserID & "&Mode=" & intMode & "&OptionID=" & strOptionID & "','_blank','toolbars=no, scrollbars, status');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------

            ' ----- Page Load ------------------------------------------
            sbScript.Append("function jsContentPageLoad() { " & vbNewLine)
            sbScript.Append("       var oSome;" & vbNewLine)
            If intAction = 30 Then
                sbScript.Append("   if(window.opener != null && window.opener.document != null) { " & vbNewLine)
                sbScript.Append("       oSome = window.opener.document.getElementById('hdLoadUserID');" & vbNewLine)
                sbScript.Append("       if(oSome != null) oSome = '" & strUserID & "';" & vbNewLine)
                sbScript.Append("       oSome = window.opener.document.getElementById('BtnSearchGo');" & vbNewLine)
                sbScript.Append("       if(oSome != null) oSome.click();" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
                sbScript.Append("//window.close();" & vbNewLine)
            End If

            If Not IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(780, 480, true);" & vbNewLine)
            End If
            sbScript.Append("   checkEmail(GetValueObj('txtMail'),1);" & vbNewLine)
            sbScript.Append("   checkWebURL(GetValueObj('txtUrl'),1);" & vbNewLine)
            sbScript.Append("   checkPhone(GetValueObj('txtPhone1'),1);" & vbNewLine)
            sbScript.Append("   checkPhone(GetValueObj('txtPhone2'),1);" & vbNewLine)
            sbScript.Append("   checkPhone(GetValueObj('txtFax'),1);" & vbNewLine)

            sbScript.Append("   oSome = GetValueObj('txtUserName');" & vbNewLine)
            sbScript.Append("   if(oSome != null) oSome.focus();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------

            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
