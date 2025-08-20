Namespace BuyerEaseBH

    Partial Class SystemConfigEntry
        Inherits System.Web.UI.Page
#Region " Class level variables "
        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public dsAssoInfo As DataSet
        Public dtHdr, dtDtl17, dtFld77, dtGenericText As DataTable

        Public strOptionID, strConfigID, strConfigSubID, strConfigDescr, strCompanyID, strAuditLog, strPLoadFx As String
        Public intDtFormat, intMode, intAction, intSaveSuccess, intErrorCode As Int16
        Public blnHdrDirty As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(SystemConfigEntry))
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strCompanyID = Trim(Request("CompanyID"))
            strConfigID = Trim(Request("ConfigID"))
            strConfigSubID = Trim(Request("ConfigSubID"))
            intMode = Val(Request("Mode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strConfigID), 2, 0)

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(strCompanyID) = "" Then strCompanyID = FrontObject.RetrieveInfo("CompanyMaster", "1=1", "ISNULL(MIN(pRowID),'')")
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)

            Me.Title = Trim(strConfigDescr)

            ErrorCode2Msg()
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' -- Validate user access rights ------------------------------------------------------
            strQry = " Select sys.MainDescr From SysData22 sys " & _
                " Inner join UserRight us on us.optionID='" & strOptionID & "' " & _
                "       And Us.UserID='" & CommonFxn.User.ID & "' and us.Extraparam=sys.MainID " & _
                " Where sys.GenID = '07' And sys.MainID = '" & strConfigID & "' "
            dsAssoInfo = CommonFxn.GetData(strQry)
            If dsAssoInfo.Tables(0).Rows.Count < 1 Then Return False
            strConfigDescr = dsAssoInfo.Tables(0).Rows(0).Item("MainDescr")
            ' -------------------------------------------------------------------------------------

            ' -- Load Configuration Details -------------------------------------------------------
            strQry = "Select co.pRowID As pRowID, " & _
                " " & _
                " co.SamplingPaddingDays, co.SamplingTnADays, co.SamplingPriceValidity,co.TnABackDateAcceptance ,co.PaddingDays, co.ExtensionPage, " & _
                " ISNULL(co.UnitID,'') As UnitID, ISNULL(co.TestReportID,'') As TestReportID, " & _
                " ISNULL(co.LCurrencyID,'') As LCurrencyID, ISNULL(co.FCurrencyID,'') As FCurrencyID, " & _
                " co.CriticalAllowed, ISNULL(co.InspectionLevel,'') As InspectionLevel, " & _
                " ISNULL(co.QLMajor,'') As QLMajor, ISNULL(co.QLMinor,'') As QLMinor, " & _
                " ISNULL(co.POActSYR10,'') As POActSYR10, ISNULL(co.POActSYS01,'') As POActSYS01, ISNULL(co.POActSYS02,'') As POActSYS02, " & _
                " ISNULL(co.IntimationExpireDuration,0) As IntimationExpireDuration, ISNULL(co.MaxIntimationExpireDuration,0) As MaxIntimationExpireDuration," & _
                " ISNULL(co.CommissionProjDays,0) As CommissionProjDays, " & _
                " " & _
                " co.EmailSuffix, co.EnableSSL, co.Copy2Self, " & _
                " co.SMTPHost, co.SMTPPort, co.SMTPUser, co.SMTPPwd,co.POP3Host, co.POP3Port, " & _
                " ISNULL(co.Container20FT,'') As Container20FT, ISNULL(co.Container40FT,'') As Container40FT, " & _
                " ISNULL(co.Container40HQ,'') As Container40HQ, ISNULL(co.Container45FT,'') As Container45FT, " & _
                " " & _
                " ISNULL(co.DelayDaysCriteria,'') As DelayDaysCriteria, co.WeeklyOff, " & _
                " ISNULL(co.DefaultSettingUserID,'') As DefaultSettingUserID, ISNULL(co.CompanyLetterHead,'') As CompanyLetterHead, " & _
                " " & _
                " co.CompanyDescr, co.CompanyDescrText, ISNULL(co.LogoImage,'') As LogoImage, " & _
                " " & _
                " co.PwdExpiryDays, co.GraceLogin, ISNULL (co.PwdType1,'0') As PwdType1, ISNULL (co.PwdType2,'0') As PwdType2, ISNULL (co.PwdType3,'0') As PwdType3, " & _
                " ISNULL (co.PwdType4,'0') As PwdType4," & _
                " co.AlertLevel, co.PageSize, co.DateFormat, co.ShowToolTip, co.ReportSelection, ISNULL(co.DashboardOptionID,'') As DashboardOptionID, " & _
                " co.GroupEmailAddress, " & _
                " ISNULL(co.BaseLanguage, '') As BaseLanguage, ISNULL(co.SecondLanguage,'') As SecondLanguage,  " & _
                " ISNULL(co.TnAMinDays, -1) As TnAMinDays, ISNULL(co.TnAMaxDays, -1) As TnAMaxDays, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",co.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",co.recAddDt) recAddDt, ISNULL(um.UserName,'') As recUserName, " & _
                " ISNULL(co.CustomerPrefix,'') As CustomerPrefix, ISNULL(co.VendorPrefix,'') As VendorPrefix, ISNULL(co.ServicePath,'') As ServicePath, " & _
                " ISNULL(co.VRating_OnTimeShip,'.6') As Rating_OnTimeShip, ISNULL(co.VRating_Claim,'.2') As Rating_Claim, ISNULL(co.VRating_Quality,'.1') As Rating_Quality, " & _
                " ISNULL(co.VRating_Social, '.05') As Rating_Social, ISNULL(co.VRating_Environment, '.05') As Rating_Environment " & _
                " From CompanyMaster co " & _
                " Left outer join UserMaster defUM On defUM.pUserID = co.DefaultSettingUserID " & _
                " Left outer join UserMaster um On um.pUserID = co.recUser " & _
                " Where co.pRowID = '" & Trim(strCompanyID) & "' " & _
                " Order by co.pRowID "

            ' -- Load Configuration Details -------------------------------------------------------
            If Val(strConfigID) = 17 Then               ' Home Page Navigation
                strQry &= "         " & Chr(253) & "            " & _
                    " Select sys.GenID, sys.MasterName, sys.Priviledge, sys.MainID, sys.MainDescr, " & _
                    " sys.SubID, sys.SubDescr, sys.Form, sys.AddOnInfo, " & _
                    " Convert(int,sys.numVal1/10) As CanChangeCaption, (sys.numVal1-(Convert(int,sys.numVal1/10)*10)) As CanChangeURL, " & _
                    " Convert(int,sys.numVal2/10) As IsApplicableIfLoggedIn, " & _
                    " (sys.numVal2-(Convert(int,sys.numVal2/10)*10)) As IsApplicableIfNotLoggedIn, " & _
                    " " & _
                    " ISNULL(ur.SubDescr,sys.SubDescr) As urSubDescr, ISNULL(ur.Form,'') As urForm, " & _
                    " ISNULL(ur.AddOnInfo,'') As urAddOnInfo, " & _
                    " Convert(int,ISNULL(ur.numVal2,sys.numVal2)/10) As ShowIfLoggedIn, " & _
                    " (ISNULL(ur.numVal2,sys.numVal2)-(Convert(int,ISNULL(ur.numVal2,sys.numVal2)/10)*10)) As ShowIfNotLoggedIn " & _
                    " " & _
                    " From sysData22 sys " & _
                    " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                    " Where sys.GenID = '21' And sys.MainID > 0 " & _
                    " Order by sys.MainID, sys.SubID "
            ElseIf Val(strConfigID) = 77 Then               ' Code Configuration
                strQry &= "         " & Chr(253) & "            " & _
                    " Select sys.GenID, sys.MasterName, sys.MainID, sys.MainDescr As ModuleName, " & _
                    " sys.SubID, sys.SubDescr as FieldName, ISNULL(ur.SubDescr,'') As urFieldName, " & _
                    " ISNULL(ur.numVal1,sys.numVal1) As IsFeedable, ISNULL(ur.numVal2,sys.numVal2) As StartSrNo, " & _
                    " ISNULL(ur.AddOnInfo,sys.AddOnInfo) As CodeFormula, sys.Form, ISNULL(ur.MoreInfo,sys.MoreInfo) As SrNoPrefix " & _
                    " From sysData22 sys " & _
                    " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                    " Where sys.GenID = '72' " & _
                    "       And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Substring(sys.Form,1,9) in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
                    "       And dbo.fnBitAndOperator(sys.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                    " Order by sys.MainID, sys.SubID "
                strQry &= "         " & Chr(253) & "            " & _
                    " Select sys.GenID, sys.MasterName, sys.MainID, sys.MainDescr As FieldName, " & _
                    " sys.SubID, sys.SubDescr as FieldID, ISNULL(ur.AddOnInfo,sys.AddOnInfo) As SepChar, " & _
                    " ISNULL(ur.numVal1,sys.numVal1) As SeriesFor, ISNULL(ur.numVal2,sys.numVal2) As SrFormat, " & _
                    " ISNULL(ur.Priviledge,sys.Priviledge) As SeqNo, sys.Form " & _
                    " From sysData22 sys " & _
                    " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                    " Where sys.GenID = '73' " & _
                    " Order by sys.MainID, sys.SubID "

            ElseIf Val(strConfigID) = 78 Then               ' Caption Configuration
                If Trim(strConfigSubID) = "" Then strConfigSubID = "76"
                strQry &= "         " & Chr(253) & "            " & _
                    " Select sys.GenID, sys.MasterName, sys.MainID, sys.MainDescr As ModuleName, sys.numVal2 As MultiLine, " & _
                    " sys.SubID, sys.SubDescr as FieldName, ISNULL(ur.SubDescr,'') As urFieldName, sys.AddOnInfo " & _
                    " From sysData22 sys " & _
                    " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                    " Where sys.GenID = '" & Trim(strConfigSubID) & "' "
                If Trim(strConfigSubID) = "76" Then
                    strQry &= " And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Substring(sys.Form,1,9) in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
                        "       And dbo.fnBitAndOperator(sys.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 "
                End If
                strQry &= " Order by sys.MainID, sys.SubID "
            ElseIf Val(strConfigID) = 79 Then               ' Rules & Policies
                strQry &= "         " & Chr(253) & "            " & _
                    " Select sys.GenID, sys.MasterName, sys.MainID, sys.MainDescr As ModuleName, sys.MoreInfo, " & _
                    " sys.SubID, sys.SubDescr as FieldName, sys.AddOnInfo, sys.numVal2 As SelectedID, " & _
                    " ISNULL(ur.numVal2, sys.numVal2) As urSelectedID " & _
                    " From sysData22 sys " & _
                    " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                    " Where sys.GenID = '" & Trim(strConfigID) & "' And sys.numVal1=1 " & _
                    "       And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Substring(sys.Form,1,9) in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
                    "       And dbo.fnBitAndOperator(sys.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                    " Order by sys.MainID, sys.SubID "
            ElseIf Val(strConfigID) = 35 Then               ' Team Structure
                If Trim(strConfigSubID) = "" Then strConfigSubID = "35"
                strQry &= "         " & Chr(253) & "            " & _
                    " Select sys.GenID, sys.MasterName, sys.MainID, sys.MainDescr As ModuleName, " & _
                    " sys.SubID, sys.SubDescr as FieldName, ISNULL(ur.SubDescr,'') As urFieldName, " & _
                    " ISNULL(ur.numVal1,sys.numVal1) As IsApplicable, " & _
                    " sys.numVal1, sys.numVal2, sys.Form, sys.AddOnInfo " & _
                    " From sysData22 sys " & _
                    " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                    " Where sys.GenID = '" & Val(strConfigSubID) & "' And sys.numVal1 = 1 " & _
                    " Order by sys.MainID, sys.AddOnInfo, sys.SubID "
            ElseIf Val(strConfigID) = 1 Then               ' GENERIC TEXT -- DEFAULT VALUE 
                If Trim(strConfigSubID) = "" Then strConfigSubID = "66"
                strQry &= "         " & Chr(253) & "            " & _
                    "   SELECT DISTINCT ISNULL(MainDescr,'') As MainDescr, MainID " & _
                    "   " & _
                    "   FROM SysData22 " & _
                    "   WHERE GenID = '" & Val(strConfigSubID) & "' " & _
                    "   ORDER BY MainID, MainDescr "
            End If

            ' -------------------------------------------------------------------------------------
            dsAssoInfo = CommonFxn.GetData(strQry)
            If dsAssoInfo.Tables(0).Rows.Count < 1 Then Return False
            dtHdr = dsAssoInfo.Tables(0)
            If dsAssoInfo.Tables.Count > 1 Then dtDtl17 = dsAssoInfo.Tables(1)
            If dsAssoInfo.Tables.Count > 2 Then dtFld77 = dsAssoInfo.Tables(2)
            If Val(strConfigID) = 1 AndAlso dsAssoInfo.Tables.Count > 1 Then dtGenericText = dsAssoInfo.Tables(1)
            ' -------------------------------------------------------------------------------------

            If Val(strConfigID) = 35 And Val(strConfigSubID) <> 35 Then
                If Not IsNothing(dtDtl17) Then If dtDtl17.Rows.Count > 0 Then strConfigDescr = "Applicability - " & Trim(dtDtl17.Rows(0).Item("MasterName"))
            End If

            strCompanyID = dtHdr.Rows(0).Item("pRowID")
            ' Audit Trail
            strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))

            btnPublish.Visible = intMode > 0 _
                And (Val(strConfigID) = 35 Or Val(strConfigID) = 77 Or Val(strConfigSubID) = 76)
            Return True
        End Function
#End Region

#Region " 01 - Default Values "
        Public Function Load01DefaultValues() As String
            If Val(strConfigID) <> 1 Then Return ""
            Dim strQry, strFxName As String
            Dim dsCombo As DataSet

            ' =========== Load Combo Data =========================================================================
            ' -- Units ----------------------------------------------------------------------------
            strQry = " Select pGenRowID, MainDescr = (Case Abbrv When '' Then MainDescr Else Abbrv End) " & _
                " From GenMst Where GenID = '050' And recEnable = 1 " & _
                " Order By MainDescr "
            ' -------------------------------------------------------------------------------------
            ' -- Inspection level -----------------------------------------------------------------
            strQry &= "             " & Chr(253) & "             " & _
                " Select pRowID, LevelDescr = (Case InspAbbrv When '' Then InspDescr Else InspAbbrv End) " & _
                " From InsplvlHdr " & _
                " Where recEnable = 1 " & _
                " Order by LevelDescr Desc "
            ' -------------------------------------------------------------------------------------
            ' -- Quality Level --------------------------------------------------------------------
            strQry &= "             " & Chr(253) & "             " & _
                " Select pRowID, QualityLevel As LevelDescr " & _
                " From QualityLevel " & _
                " Where recEnable = 1 " & _
                " Order by LevelDescr Desc "
            ' -------------------------------------------------------------------------------------
            ' -- Containers -----------------------------------------------------------------------
            strQry &= "             " & Chr(253) & "             " & _
                " Select pGenRowID, MainDescr, 1 as recType " & _
                " From GenMst Where GenID = '325' And recEnable = 1 " & _
                "             UNION           " & _
                " Select '' As pGenRowID, '[not selected]' As MainDescr, 0 as recType " & _
                " Order By recType, MainDescr "
            ' -------------------------------------------------------------------------------------
            ' -- Currency -------------------------------------------------------------------------
            strQry &= "             " & Chr(253) & "             " & _
                " Select pGenRowID, MainDescr = (Case Abbrv When '' Then MainDescr Else Abbrv End) " & _
                " From GenMst Where GenID = '180' And recEnable = 1 " & _
                " Order By MainDescr "
            ' -------------------------------------------------------------------------------------
            ' -- Addmin Users ---------------------------------------------------------------------
            strQry &= "             " & Chr(253) & "             " & _
                " Select pUserID, UserName " & _
                " From UserMaster Where recEnable = 1 And IsAdmin = 1 " & _
                " Order By UserName "
            ' -------------------------------------------------------------------------------------
            ' -- Activity List --------------------------------------------------------------------
            strQry &= "             " & Chr(253) & "             " & _
                " SELECT '' As pGenRowID, '[System]' As MainDescr " & _
                " UNION Select pGenRowID, MainDescr " & _
                " From GenMst Where GenID = '045' And pGenRowID not like 'SY%' And recEnable = 1 " & _
                " Order By MainDescr "
            ' -------------------------------------------------------------------------------------
            ' -- Test Report List -----------------------------------------------------------------
            strQry &= "             " & Chr(253) & "             " & _
                " SELECT '' As pGenRowID, '[Not Selected]' As MainDescr " & _
                " UNION Select pGenRowID, MainDescr " & _
                " From GenMst Where GenID = '045' And pGenRowID not like 'SY%' And recEnable = 1 And ISNULL(numVal3,0) in (1,7) " & _
                " Order By MainDescr "
            ' -------------------------------------------------------------------------------------
            dsCombo = CommonFxn.GetData(strQry)
            ' =====================================================================================================

            ' =========== Fill Combo Data =========================================================================
            strFxName = ""
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(0), "cboUnit", "hdUnitID", "document.Form1.")
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(1), "cboInspectionLevel", "hdInspectionLevel", "document.Form1.")
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(2), "cboQLMajor", "hdQLMajor", "document.Form1.")
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(2), "cboQLMinor", "hdQLMinor", "document.Form1.")

            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(3), "cboContainer20FT", "hdContainerID20FT", "document.Form1.")
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(3), "cboContainer40FT", "hdContainerID40FT", "document.Form1.")
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(3), "cboContainer40HQ", "hdContainerID40HQ", "document.Form1.")
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(3), "cboContainer45FT", "hdContainerID45FT", "document.Form1.")

            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(4), "cboLCurrency", "hdLCurrencyID", "document.Form1.")
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(4), "cboFCurrency", "hdFCurrencyID", "document.Form1.")

            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(5), "cboDefaultSettingUserID", "hdDefaultSettingUserID", "document.Form1.")

            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(6), "cboPOActSYR10", "hdPOActSYR10", "document.Form1.")
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(6), "cboPOActSYS01", "hdPOActSYS01", "document.Form1.")
            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(6), "cboPOActSYS02", "hdPOActSYS02", "document.Form1.")

            strFxName &= FrontObject.FillDropDownJS(dsCombo.Tables(7), "cboTestReport", "hdTestReportID", "document.Form1.")
            ' =====================================================================================================

            Return strFxName
        End Function
        Public Sub Display01DefaultValues()
            If Val(strConfigID) <> 1 Then Exit Sub

            Dim intLoop, iVal As Integer
            Dim strValue, arrValue() As String

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' =========== Default Settings ========================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Default Settings&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Admin Users ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Default User&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboDefaultSettingUserID' name='cboDefaultSettingUserID' onclick='SetComboValue(this.value, document.Form1.hdDefaultSettingUserID)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdDefaultSettingUserID' id='hdDefaultSettingUserID' value='" & dtHdr.Rows(0).Item("DefaultSettingUserID") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Company Letter Head =====================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Company Letter Head&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Logo -----------------------------------------------------
            intLoop = Val(Mid(Trim(dtHdr.Rows(0).Item("CompanyLetterHead")), 1, 1)) : iVal = 0
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Logo&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write(FrontObject.BuildHTMLCombo("None~0|Left-Top~1|Center-Top~2|Right-Top~3", "cboCompanyLetterHead0", Format(intLoop, "0"), _
                "SetComboBoxByID(" & Chr(34) & "cboCompanyLetterHead0" & Chr(34) & "," & Chr(34) & "hdCompanyLetterHead0" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")", _
                iVal, intMode > 0, "100%", "", "InputBorder questext2"))
            Response.Write("<input type='hidden' name='hdCompanyLetterHead0' id='hdCompanyLetterHead0' value='" & Format(intLoop, "0") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            ' -- Company Name ---------------------------------------------
            intLoop = Val(Mid(Trim(dtHdr.Rows(0).Item("CompanyLetterHead")), 2, 1)) : iVal = 0
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Name&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write(FrontObject.BuildHTMLCombo("None~0|Left-Top~1|Center-Top~2|Right-Top~3|Left-Bottom~6|Center-Bottom~7|Right-Bottom~8", "cboCompanyLetterHead1", Format(intLoop, "0"), _
                "SetComboBoxByID(" & Chr(34) & "cboCompanyLetterHead1" & Chr(34) & "," & Chr(34) & "hdCompanyLetterHead1" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")", _
                iVal, intMode > 0, "100%", "", "InputBorder questext2"))
            Response.Write("<input type='hidden' name='hdCompanyLetterHead1' id='hdCompanyLetterHead1' value='" & Format(intLoop, "0") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            ' -- Address --------------------------------------------------
            intLoop = Val(Mid(Trim(dtHdr.Rows(0).Item("CompanyLetterHead")), 3, 1)) : iVal = 0
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Address&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write(FrontObject.BuildHTMLCombo("None~0|Left-Top~1|Center-Top~2|Right-Top~3|Left-Bottom~6|Center-Bottom~7|Right-Bottom~8", "cboCompanyLetterHead2", Format(intLoop, "0"), _
                "SetComboBoxByID(" & Chr(34) & "cboCompanyLetterHead2" & Chr(34) & "," & Chr(34) & "hdCompanyLetterHead2" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")", _
                iVal, intMode > 0, "100%", "", "InputBorder questext2"))
            Response.Write("<input type='hidden' name='hdCompanyLetterHead2' id='hdCompanyLetterHead2' value='" & Format(intLoop, "0") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Sampling ================================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Sampling&nbsp;</td>")
            Response.Write("</tr>")

            ' -- TnA Days -------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;T &amp; A Period&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtSamplingTnADays' name='txtSamplingTnADays' type='text' maxLength='5' value=" & Format(dtHdr.Rows(0).Item("SamplingTnADays"), "0") & " " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:50px;Text-Align:Right' tabindex='11' />")
            Response.Write("&nbsp;days&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Padding Days ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Padding&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtSamplingPaddingDays' name='txtSamplingPaddingDays' type='text' maxLength='5' value='" & Format(dtHdr.Rows(0).Item("SamplingPaddingDays"), "0") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:50px;Text-Align:Right' tabindex='12' />")
            Response.Write("&nbsp;days&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Price Validity --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Price Validity&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtSamplingPriceValidity' name='txtSamplingPriceValidity' type='text' maxLength='5' value='" & Format(dtHdr.Rows(0).Item("SamplingPriceValidity"), "0") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:50px;Text-Align:Right' tabindex='12' />")
            Response.Write("&nbsp;months&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- T & A Before Days Acceptance --------------------------------------------
            Dim days As String = 0
            Dim days1 As String = ""
            If DBNull.Value.Equals(dtHdr.Rows(0).Item("TnABackDateAcceptance")) Or Val(dtHdr.Rows(0).Item("TnABackDateAcceptance")) = -1 Then
                days = ""
                days1 = ""
            Else
                days = Format(dtHdr.Rows(0).Item("TnABackDateAcceptance"), "0")
                days1 = "Days"
            End If
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;T & A Before Acceptance Date&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtBeforeDayAcceptance' name='txtBeforeDayAcceptance' type='text' maxLength='5' value='" & days.ToString & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:50px;Text-Align:Right' tabindex='12' />")
            Response.Write("&nbsp;" + days1 + "&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Purchase Order ==========================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Purchase Order&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Padding Days ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Padding&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='2' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtPaddingDays' name='txtPaddingDays' type='text' maxLength='5' value=" & Format(dtHdr.Rows(0).Item("PaddingDays"), "0") & " " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:60px;Text-Align:Right' tabindex='21' />")
            Response.Write("&nbsp;days&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Permissible Extension Limit ------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Permissible Extension Limit&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='2' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtExtensionPage' name='txtExtensionPage' type='text' maxLength='10' value=" & Format(dtHdr.Rows(0).Item("ExtensionPage"), "0") & " " & IIf(intMode > 0, " onblur='checkNumeric(this)' ", " readonly ") & " class='InputNoBorder questext2' style='width:60px;Text-Align:Right' tabindex='22' />")
            Response.Write("&nbsp;%&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Commission Projection Days -------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Commission After&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='2' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtCommDays' name='txtCommDays' type='text' maxLength='4' value=" & Format(dtHdr.Rows(0).Item("CommissionProjDays"), "0") & " " & IIf(intMode > 0, " onblur='checkNumeric(this)' ", " readonly ") & " class='InputNoBorder questext2' style='width:60px;Text-Align:Right' tabindex='23' />")
            Response.Write("&nbsp;days&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Unit of Measurement --------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Unit of Measurement&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboUnit' name='cboUnit' onclick='SetComboValue(this.value, document.Form1.hdUnitID)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdUnitID' id='hdUnitID' value='" & dtHdr.Rows(0).Item("UnitID") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Unit of Measurement --------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Test Report&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboTestReport' name='cboTestReport' onclick='SetComboValue(this.value, document.Form1.hdTestReportID)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdTestReportID' id='hdTestReportID' value='" & dtHdr.Rows(0).Item("TestReportID") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Local Currency -------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Local Currency&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboLCurrency' name='cboLCurrency' onclick='SetComboValue(this.value, document.Form1.hdLCurrencyID)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdLCurrencyID' id='hdLCurrencyID' value='" & dtHdr.Rows(0).Item("LCurrencyID") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Forex Currency -------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' colspan='2' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Forex Currency&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboFCurrency' name='cboFCurrency' onclick='SetComboValue(this.value, document.Form1.hdFCurrencyID)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdFCurrencyID' id='hdFCurrencyID' value='" & dtHdr.Rows(0).Item("FCurrencyID") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Delay Days Criteria =====================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Activity Delays - Color Configuration&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Delay Days Criteria - Color Codes ------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='100%' align='center' colspan='4' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("<table  id='DelayColorCode_Table' name='DelayColorCode_Table' cellspacing='0' cellpadding='1' width='300px' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Quality =================================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Quality&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Critical Defective Pieces Allowed ------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Critical Defects&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtCriticalAllowed' name='txtCriticalAllowed' type='text' maxLength='5' value=" & Format(dtHdr.Rows(0).Item("CriticalAllowed"), "0") & " " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:60px;Text-Align:Right' tabindex='64' />")
            Response.Write("&nbsp;pieces allowed&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Inspection Level -----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' colspan='1' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Inspection Level&nbsp;</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboInspectionLevel' name='cboInspectionLevel' onclick='SetComboValue(this.value, document.Form1.hdInspectionLevel)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdInspectionLevel' id='hdInspectionLevel' value='" & dtHdr.Rows(0).Item("InspectionLevel") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Quality Level (Major) ------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' colspan='1' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Quality Level <sup>Major</sup>&nbsp;</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboQLMajor' name='cboQLMajor' onclick='SetComboValue(this.value, document.Form1.hdQLMajor)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdQLMajor' id='hdQLMajor' value='" & dtHdr.Rows(0).Item("QLMajor") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Quality Level (Minor) ------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' colspan='1' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Quality Level <sup>Minor</sup>&nbsp;</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboQLMinor' name='cboQLMinor' onclick='SetComboValue(this.value, document.Form1.hdQLMinor)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdQLMinor' id='hdQLMinor' value='" & dtHdr.Rows(0).Item("QLMinor") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Activity PPI ---------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' colspan='1' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Pre-Production Inspection&nbsp;</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboPOActSYR10' name='cboPOActSYR10' onclick='SetComboValue(this.value, document.Form1.hdPOActSYR10)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdPOActSYR10' id='hdPOActSYR10' value='" & dtHdr.Rows(0).Item("POActSYR10") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Activity PI ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' colspan='1' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Prelim Inspection&nbsp;</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboPOActSYS01' name='cboPOActSYS01' onclick='SetComboValue(this.value, document.Form1.hdPOActSYS01)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdPOActSYS01' id='hdPOActSYS01' value='" & dtHdr.Rows(0).Item("POActSYS01") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Activity Mid ---------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' colspan='1' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Mid Inspection&nbsp;</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='left' class='BorderBottom questext2'>")
            Response.Write("<select id='cboPOActSYS02' name='cboPOActSYS02' onclick='SetComboValue(this.value, document.Form1.hdPOActSYS02)' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
            Response.Write("<input type='hidden' name='hdPOActSYS02' id='hdPOActSYS02' value='" & dtHdr.Rows(0).Item("POActSYS02") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Intimation Expire ----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' colspan='1' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Acceptance Warning for&nbsp;</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='left' class='BorderBottom questext2'>")
            Response.Write("<input id='txtIntimationExpireDuration' name='txtIntimationExpireDuration' type='text' maxLength='5' value=" & Format(dtHdr.Rows(0).Item("IntimationExpireDuration"), "0") & " " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:60px;Text-Align:Right' tabindex='64' />")
            Response.Write("&nbsp;hours&nbsp;</td>")
            Response.Write("<td width='30%' colspan='1' rowspan='2' class='BorderRight BorderBottom questext2'>Leave Zero<br />to disable</td>")
            Response.Write("</tr>")

            ' -- Maximum Intimation Expire ---------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' colspan='1' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Auto Acceptance after&nbsp;</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='left' class='BorderBottom questext2'>")
            Response.Write("<input id='txtMaxIntimationExpireDuration' name='txtMaxIntimationExpireDuration' type='text' maxLength='5' value=" & Format(dtHdr.Rows(0).Item("MaxIntimationExpireDuration"), "0") & " " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:60px;Text-Align:Right' tabindex='64' />")
            Response.Write("&nbsp;hours&nbsp;</td>")
            ' Response.Write("<td noWrap width='30%' colspan='1' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Logistics ===============================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Logistics&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Containers ------------------------------------------------
            arrValue = Split("20FT|40FT|40HQ|45FT", "|")
            For intLoop = 0 To arrValue.Length - 1
                Response.Write("<tr>")
                Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Container " & arrValue(intLoop) & "&nbsp;</td>")
                Response.Write("<td noWrap width='60%' colspan='2' align='left' class='BorderBottom questext2'>")
                Response.Write("<select id='cboContainer" & arrValue(intLoop) & "' name='cboContainer" & arrValue(intLoop) & "' onclick='SetComboValue(this.value, document.Form1.hdContainerID" & arrValue(intLoop) & ")' class='InputBorder questext2' style='width:100%;' " & IIf(intMode > 0, "", "disabled") & "></select>")
                Response.Write("<input type='hidden' name='hdContainerID" & arrValue(intLoop) & "' id='hdContainerID" & arrValue(intLoop) & "' value='" & dtHdr.Rows(0).Item("Container" & arrValue(intLoop)) & "' />")
                Response.Write("</td>")
                Response.Write("<td noWrap width='30%' colspan='1' align='left' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
                Response.Write("</tr>")
            Next

            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================


            ' =========== Commission Note =========================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Commission Note Prefix&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Customer -------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Customer Prefix&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtCustomerPrefix' name='txtCustomerPrefix' type='text' maxLength='5' value='" & dtHdr.Rows(0).Item("CustomerPrefix") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='' tabindex='11' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Vendor ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Vendor Prefix&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtVendorPrefix' name='txtVendorPrefix' type='text' maxLength='5' value='" & dtHdr.Rows(0).Item("VendorPrefix") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='' tabindex='12' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Vendor Rating Weightage =================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Vendor Rating Weightage&nbsp;</td>")
            Response.Write("</tr>")

            ' -- On Time Shipment ------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;On-Time Shipment&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtVRW_OnTimeShip' name='txtVRW_OnTimeShip' type='text' maxLength='5' value='" & dtHdr.Rows(0).Item("Rating_OnTimeShip") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='' tabindex='11' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Claim Settlement ------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Shipment Claim&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtVRW_Claim' name='txtVRW_Claim' type='text' maxLength='5' value='" & dtHdr.Rows(0).Item("Rating_Claim") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='' tabindex='12' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Quality Compliance -----------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Quality Compliance&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtVRW_Quality' name='txtVRW_Quality' type='text' maxLength='5' value='" & dtHdr.Rows(0).Item("Rating_Quality") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='' tabindex='12' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Social Compliance -----------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Social Compliance&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtVRW_Social' name='txtVRW_Social' type='text' maxLength='5' value='" & dtHdr.Rows(0).Item("Rating_Social") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='' tabindex='12' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Environment Compliance -----------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Environment Compliance&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtVRW_Environment' name='txtVRW_Environment' type='text' maxLength='5' value='" & dtHdr.Rows(0).Item("Rating_Environment") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='' tabindex='12' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Service Path ============================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Service Path&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Path -------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Service Path&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtServicePath' name='txtServicePath' type='text' maxLength='5' value='" & dtHdr.Rows(0).Item("ServicePath") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='' tabindex='11' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' =====================================================================================================


            ' =========== Generic Text ============================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='4' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Generic Text&nbsp;</td>")
            Response.Write("</tr>")
            If Not IsNothing(dtGenericText) Then
                For intLoop = 0 To dtGenericText.Rows.Count - 1
                    Response.Write("<tr>")
                    Response.Write("<td noWrap width='10%' align='center' colspan='4' class='BorderLeft BorderRight BorderBottom questext2'>")
                    Response.Write("<input type='button' name='btn_" & Trim(dtGenericText.Rows(intLoop).Item("MainID")) & "' " & _
                                   " id='btn_" & Trim(dtGenericText.Rows(intLoop).Item("MainID")) & "' class='InputButtonBorder XXSmall' style='width:80%; height:20px' " & _
                                   " onclick='javascript:openGenericText(" & Chr(34) & Trim(dtGenericText.Rows(intLoop).Item("MainID")) & Chr(34) & "," & Chr(34) & Trim(dtGenericText.Rows(intLoop).Item("MainDescr")) & Chr(34) & ")' value='" & Trim(dtGenericText.Rows(intLoop).Item("MainDescr")) & "' />")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                Next
            End If
            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================


            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='4' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSaveDefaultValues' id='btnSaveDefaultValues' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:SaveDefaultValues()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub

#End Region

#Region " 02 - Email Setup "
        Public Sub Display02EmailSetup()
            If Val(strConfigID) <> 2 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' -- Email Suffix & Copy 2 Self -------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='5%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Email Suffix&nbsp;</td>")
            Response.Write("<td noWrap width='40%' colspan='3' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtEmailSuffix' name='txtEmailSuffix' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("EmailSuffix"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' tabindex='21' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='55%' colspan='3' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type='checkbox' name='chkCopy2Self' id='chkCopy2Self' value=1 " & IIf(dtHdr.Rows(0).Item("Copy2Self") = 1, " checked ", "") & " " & IIf(intMode > 0, "", "disabled ") & " tabindex='22' />")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkCopy2Self)'>")
            Response.Write("Mark a copy (BCC) to the sender</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -- SMTP Host & SMTP Port ------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='5%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;SMTP Host&nbsp;</td>")
            Response.Write("<td noWrap width='40%' colspan='3' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtSMTPHost' name='txtSMTPHost' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("SMTPHost"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' tabindex='31'>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='5%' class='BorderRight BorderBottom questext2'>&nbsp;SMTP Port&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='2' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtSMTPPort' name='txtSMTPPort' type='text' maxLength='100' value='" & dtHdr.Rows(0).Item("SMTPPort") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:100%' tabindex='32'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -- SMTP User, Password, & SSL -------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='5%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;SMTP User ID&nbsp;</td>")
            Response.Write("<td noWrap width='20%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtSMTPUser' name='txtSMTPUser' type='text' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("SMTPUser"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:200px' tabindex='41'>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='5%' class='BorderRight BorderBottom questext2'>&nbsp;Password&nbsp;</td>")
            Response.Write("<td noWrap width='15%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtSMTPPwd' name='txtSMTPPwd' type='password' maxLength='50' value='" & Replace(dtHdr.Rows(0).Item("SMTPPwd"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:200px' tabindex='42'>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='55%' colspan='3' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type='checkbox' name='chkEnableSSL' id='chkEnableSSL' value=1 " & IIf(dtHdr.Rows(0).Item("EnableSSL") = 1, " checked ", "") & " " & IIf(intMode > 0, "", "disabled ") & " tabindex='46' />")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkEnableSSL)'>")
            Response.Write("SMTP has SSL enabled</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -- POP3 Host & POP3 Port ------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='5%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;POP3 Host&nbsp;</td>")
            Response.Write("<td noWrap width='40%' colspan='3' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtPOP3Host' name='txtPOP3Host' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("POP3Host"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' tabindex='48'>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='5%' class='BorderRight BorderBottom questext2'>&nbsp;POP3 Port&nbsp;</td>")
            Response.Write("<td noWrap width='50%' colspan='2' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtPOP3Port' name='txtPOP3Port' type='text' maxLength='100' value='" & dtHdr.Rows(0).Item("POP3Port") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:100%' tabindex='49'>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td noWrap colspan='7' class='FourPX'><nbsp;</td></tr>")

            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='7' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSaveEmailSetup' id='btnSaveEmailSetup' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:SaveEmailSetup()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub
#End Region

#Region " 03 - Weekly-off "
        Public Sub Display03WeeklyOff()
            If Val(strConfigID) <> 3 Then Exit Sub

            Dim intLoop As Integer
            Dim dtDate As Date

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            dtDate = Now.AddDays(0 - Now.DayOfWeek)
            For intLoop = 1 To 7
                Response.Write("<tr>")
                Response.Write("<td width='1%' align='right' class='BorderLeft BorderBottom'>&nbsp;")
                Response.Write("<input type='checkbox' name='chkWeeklyOff' id='chkWeeklyOff' value=1 " & IIf(Val(Mid(dtHdr.Rows(0).Item("WeeklyOff"), intLoop, 1)) = 1, " checked ", "") & " " & IIf(intMode > 0, "", "disabled ") & " />&nbsp;")
                Response.Write("</td>")
                Response.Write("<td align='left' class='BorderRight BorderBottom'>")
                Response.Write("" & Format(dtDate, "dddd") & "&nbsp;&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")

                dtDate = dtDate.AddDays(1)
            Next

            Response.Write("<tr><td noWrap colspan='3' class='FourPX'><nbsp;</td></tr>")

            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='1' align='left' valign='top' class=''>")
            If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)), "04") Then
                Response.Write("<input type='button' name='btnHolidays' id='btnHolidays' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:CallHolidays()' value='Holidays' />")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td noWrap colspan='2' align='right' valign='top' class=''>&nbsp;")
            If intMode > 0 Then
                Response.Write("<input type='button' name='btnSaveWeeklyOff' id='btnSaveWeeklyOff' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:SaveWeeklyOff()' value='Update' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub
#End Region

#Region " 09 - Password Policy "
        Public Sub Display09PasswordPolicy()
            If Val(strConfigID) <> 9 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' =========== Password Policy =========================================================================
            ' -- Password Validity -----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Password Validity&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtPwdExpiryDays' name='txtPwdExpiryDays' type='text' maxLength='5' value=" & Format(dtHdr.Rows(0).Item("PwdExpiryDays"), "0") & " " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:60px;Text-Align:Right' tabindex='21' />")
            Response.Write("&nbsp;days&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Grace Login Allowed --------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Grace Login Allowed&nbsp;</td>")
            Response.Write("<td noWrap width='90%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtGraceLogin' name='txtGraceLogin' type='text' maxLength='5' value='" & Format(dtHdr.Rows(0).Item("GraceLogin"), "0") & "' " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:60px;Text-Align:Right' tabindex='23' />")
            Response.Write("&nbsp;times&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Must Cantain ==========================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='6' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Password Must Cantain &nbsp;</td>")
            Response.Write("</tr>")
            ' =========== Characters  =========================================================================
            Response.Write("<tr>")
            Response.Write("<td  colspan='6' align='left' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("<input type=checkbox id='CheChar' name='CheChar' value= 1 " & IIf(dtHdr.Rows(0).Item("PwdType1") = 1, " checked ", "") & " " & IIf(intMode > 0, "", "disabled ") & "  tabindex='22'>")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.CheChar)'>")
            Response.Write("Characters</a>&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' =========== Number =========================================================================

            Response.Write("<tr>")
            Response.Write("<td  colspan='6' align='left' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("<input type=checkbox id='CheNum' name='CheNum' value=1 " & IIf(dtHdr.Rows(0).Item("PwdType2") = 1, " checked ", "") & " " & IIf(intMode > 0, "", "disabled ") & " tabindex='22'>")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.CheNum)'>")
            Response.Write("Number</a>&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' =========== Upper  Lower Later =========================================================================

            Response.Write("<tr>")
            Response.Write("<td  colspan='6' align='left' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("<input type=checkbox id='UpperLowerLater' name='UpperLowerLater' value=1 " & IIf(dtHdr.Rows(0).Item("PwdType3") = 1, " checked ", "") & " " & IIf(intMode > 0, "", "disabled ") & " tabindex='22'>")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.UpperLowerLater)'>")
            Response.Write("Upper  Lower Later</a>&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' =========== Special Characters =========================================================================

            Response.Write("<tr>")
            Response.Write("<td  colspan='6' align='left' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("<input type=checkbox id='SpecialCharacters' name='SpecialCharacters' value=1 " & IIf(dtHdr.Rows(0).Item("PwdType4") = 1, " checked ", "") & " " & IIf(intMode > 0, "", "disabled ") & " tabindex='22'>")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.SpecialCharacters)'>")
            Response.Write("Special Characters</a>&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            

            Response.Write("</td>")
            Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")
            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='4' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSavePasswordPolicy' id='btnSavePasswordPolicy' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:SavePasswordPolicy()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub
#End Region

#Region " 10 - Reset User Alert Level "
        Public Sub Display10UserPreferences()
            If Val(strConfigID) <> 10 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' =========== User Preferences ========================================================================
            ' -- Page Size -------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Page Size&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtPageSize' name='txtPageSize' type='text' maxLength='5' value=" & Format(dtHdr.Rows(0).Item("PageSize"), "0") & " " & IIf(intMode > 0, " onblur='checkInteger(this,0)' ", " readonly ") & " class='InputNoBorder questext2' style='width:60px;Text-Align:Right' tabindex='64' />")
            Response.Write("&nbsp;entries per page&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetUserAlertLevel(" & Chr(34) & "Page Size" & Chr(34) & ", document.Form1.txtPageSize.value)'>set for all users</a>")
            ' Response.Write("<input type='button' name='btnResetUserAlertLevel' id='btnResetUserAlertLevel'  class='InputButtonBorder XXSmall' style='width:100px; height:20px' onclick='javascript:ResetUserAlertLevel()' value='Set All User' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Date Format -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Date Format&nbsp;</td>")
            Response.Write("<td noWrap width='30%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write("<input type=radio id='rdDateFormat' name='rdDateFormat' value='1' " & IIf(dtHdr.Rows(0).Item("DateFormat") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdAlertLevel[0], document.Form1.hdAlertLevel)'' TabIndex='53' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdDateFormat[0], document.Form1.hdDateFormat)'", "") & " />Day/Month/year</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='2' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type=radio id='rdDateFormat' name='rdDateFormat' value='2' " & IIf(dtHdr.Rows(0).Item("DateFormat") <> 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdAlertLevel[1], document.Form1.hdAlertLevel)'' TabIndex='54' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdDateFormat[1], document.Form1.hdDateFormat)'", "") & " />Month/Day/year</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetUserAlertLevel(" & Chr(34) & "Date Format" & Chr(34) & ", document.Form1.hdDateFormat.value)'>set for all users</a>")
            Response.Write("<input type='hidden' id='hdDateFormat' name='hdDateFormat' value='" & dtHdr.Rows(0).Item("DateFormat") & "' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Tooltip ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Tooltip&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write("<input type=radio id='rdShowToolTip' name='rdShowToolTip' value='1' " & IIf(dtHdr.Rows(0).Item("ShowToolTip") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdAlertLevel[0], document.Form1.hdAlertLevel)'' TabIndex='53' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdShowToolTip[0], document.Form1.hdShowToolTip)'", "") & " />Show</a>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='2' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type=radio id='rdShowToolTip' name='rdShowToolTip' value='0' " & IIf(dtHdr.Rows(0).Item("ShowToolTip") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdAlertLevel[1], document.Form1.hdAlertLevel)'' TabIndex='54' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdShowToolTip[1], document.Form1.hdShowToolTip)'", "") & " />Hide</a>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetUserAlertLevel(" & Chr(34) & "Show Tooltip" & Chr(34) & ", document.Form1.hdShowToolTip.value)'>set for all users</a>")
            Response.Write("<input type='hidden' id='hdShowToolTip' name='hdShowToolTip' value='" & dtHdr.Rows(0).Item("ShowToolTip") & "' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Alert Levels ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Alert Levels&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write("<input type=radio id='rdAlertLevel' name='rdAlertLevel' value='0' " & IIf(dtHdr.Rows(0).Item("AlertLevel") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdAlertLevel[0], document.Form1.hdAlertLevel)'' TabIndex='53' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdAlertLevel[0], document.Form1.hdAlertLevel)'", "") & " />Order Line (PO+Item)</a>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='20%' colspan='1' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type=radio id='rdAlertLevel' name='rdAlertLevel' value='1' " & IIf(dtHdr.Rows(0).Item("AlertLevel") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdAlertLevel[1], document.Form1.hdAlertLevel)'' TabIndex='54' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdAlertLevel[1], document.Form1.hdAlertLevel)'", "") & " />Purchase Order</a>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='10%' colspan='1' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type=radio id='rdAlertLevel' name='rdAlertLevel' value='2' " & IIf(dtHdr.Rows(0).Item("AlertLevel") = 2, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdAlertLevel[2], document.Form1.hdAlertLevel)'' TabIndex='54' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdAlertLevel[2], document.Form1.hdAlertLevel)'", "") & " />Item</a>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetUserAlertLevel(" & Chr(34) & "Alert level" & Chr(34) & ", document.Form1.hdAlertLevel.value)'>set for all users</a>")
            Response.Write("<input type='hidden' id='hdAlertLevel' name='hdAlertLevel' value='" & dtHdr.Rows(0).Item("AlertLevel") & "' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Report Selection ------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Report Sub-system&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='1' align='left' class='BorderBottom questext2'>")
            Response.Write("<input type=radio id='rdReportSelection' name='rdReportSelection' value='0' " & IIf(dtHdr.Rows(0).Item("ReportSelection") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdReportSelection[0], document.Form1.hdReportSelection)'' TabIndex='53' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdReportSelection[0], document.Form1.hdReportSelection)'", "") & " />Open Report</a>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='30%' colspan='2' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type=radio id='rdReportSelection' name='rdReportSelection' value='1' " & IIf(dtHdr.Rows(0).Item("ReportSelection") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdReportSelection[1], document.Form1.hdReportSelection)'' TabIndex='54' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdReportSelection[1], document.Form1.hdReportSelection)'", "") & " />Open Selection Criteria</a>")
            Response.Write("</td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetUserAlertLevel(" & Chr(34) & "Report Selection" & Chr(34) & ", document.Form1.hdReportSelection.value)'>set for all users</a>")
            Response.Write("<input type='hidden' id='hdReportSelection' name='hdReportSelection' value='" & dtHdr.Rows(0).Item("ReportSelection") & "' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Dashboard OptionID ----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Default Dashboard&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write(FrontObject.FillHTMLComboOptionList("cboDashboardOptionID", Trim(dtHdr.Rows(0).Item("DashboardOptionID")), True, "", "", "o.IsCandidate = 1", "[BuyerEase Dashboard]", "96%"))
            Response.Write("</td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetSelectedUserPreference(" & Chr(34) & "Default Dashboard" & Chr(34) & ", " & Chr(34) & "DashboardOptionID" & Chr(34) & ", GetValueByID(" & Chr(34) & "cboDashboardOptionID" & Chr(34) & "))'>set for users...</a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Base Language ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Base Language&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write(FrontObject.FillHTMLComboGenDef("cboBaseLanguage", "387", Trim(dtHdr.Rows(0).Item("BaseLanguage")), True, "", "", "", "[English]", "", "96%"))
            Response.Write("</td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetSelectedUserPreference(" & Chr(34) & "Base Language" & Chr(34) & ", " & Chr(34) & "BaseLanguage" & Chr(34) & ", GetValueByID(" & Chr(34) & "cboBaseLanguage" & Chr(34) & "))'>set for users...</a>")
            Response.Write("</td>")
            Response.Write("</tr>")


            ' -- Second Language --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Second Language&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='3' align='left' class='BorderRight BorderBottom questext2'>")
            Response.Write(FrontObject.FillHTMLComboGenDef("cboSecondLanguage", "387", Trim(dtHdr.Rows(0).Item("SecondLanguage")), True, "", "", "", "[English]", "", "96%"))
            Response.Write("</td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetSelectedUserPreference(" & Chr(34) & "Second Language" & Chr(34) & ", " & Chr(34) & "SecondLanguage" & Chr(34) & ", GetValueByID(" & Chr(34) & "cboSecondLanguage" & Chr(34) & "))'>set for users...</a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- TnA Min Days -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Back Lock For&nbsp;</td>")
            Response.Write("<td noWrap width='10%' align='left' class='BorderBottom questext2'>")
            Response.Write("<input type='text' id='txtTnAMinDays' name='txtTnAMinDays' value ='" & Val(dtHdr.Rows(0).Item("TnAMinDays")) & "' class='InputNoBorder questext2' style='background-color: transparent; width:60px; TEXT-ALIGN: right;' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='right' class='BorderRight BorderBottom questext2 Italic'>Set -1 To disable&nbsp;<td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetSelectedUserPreference(" & Chr(34) & "Back Lock For" & Chr(34) & ", " & Chr(34) & "TnAMinDays" & Chr(34) & ", GetValueByID(" & Chr(34) & "txtTnAMinDays" & Chr(34) & "))'>set for users...</a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- TnA Max Days -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Advance Update&nbsp;</td>")
            Response.Write("<td noWrap width='10%' align='left' class='BorderBottom questext2'>")
            Response.Write("<input type='text' id='txtTnAMaxDays' name='txtTnAMaxDays' value ='" & Val(dtHdr.Rows(0).Item("TnAMaxDays")) & "' class='InputNoBorder questext2' style='background-color: transparent; width:60px; TEXT-ALIGN: right;' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='60%' colspan='2' align='right' class='BorderRight BorderBottom questext2 Italic'>Set -1 To disable&nbsp;<td>")
            Response.Write("<td noWrap width='20%' colspan='2' align='center' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a class='questext2 Italic' href='javascript:ResetSelectedUserPreference(" & Chr(34) & "Advance Update" & Chr(34) & ", " & Chr(34) & "TnAMaxDays" & Chr(34) & ", GetValueByID(" & Chr(34) & "txtTnAMaxDays" & Chr(34) & "))'>set for users...</a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td noWrap colspan='6' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            ' =========== Group Email ID ==========================================================================
            ' -- Caption --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap colspan='6' class='silver BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>&nbsp;Alert 'n' Exceptions Report&nbsp;</td>")
            Response.Write("</tr>")

            ' -- Group Email ID -------------------------------------------
            Response.Write("<tr height='20px'>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight questext2'>&nbsp;Group Email ID&nbsp;</td>")
            Response.Write("<td noWrap colspan='5' width='90%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtGroupEmailAddress' name='txtGroupEmailAddress' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("GroupEmailAddress"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' tabindex='61' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr height='20px'>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight questext2'>&nbsp;</td>")
            Response.Write("<td noWrap colspan='5' width='90%' class='BorderRight questext2'>")
            Response.Write("<a class='questext2 Italic' href='javascript:AlertNException(" & Chr(34) & "212045" & Chr(34) & ")'>send mail for ALL Alerts related to PURCHASE ORDER</a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr height='20px'>")
            Response.Write("<td noWrap width='10%' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td noWrap colspan='5' width='90%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a class='questext2 Italic' href='javascript:AlertNException(" & Chr(34) & "212047" & Chr(34) & ")'>send mail for ALL Alerts related to SAMPLING</a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td noWrap colspan='6' class='FourPX'>&nbsp;</td></tr>")
            ' =====================================================================================================

            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='6' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSaveUserPreferences' id='btnSaveUserPreferences' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:SaveUserPreferences()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ResetUserAlertLevel(ByVal strfldName As String, ByVal intValue As Integer) As Integer
            Dim strQry As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            strQry = " Update UserMaster set " & strfldName & " = " & intValue & " "
            ResetUserAlertLevel = CommonFxn.ExecuteQuery(strQry)
        End Function
#End Region

#Region " 17 - Home Page Navigation "
        Public Sub Display17HomePageNavigation()
            If Val(strConfigID) <> 17 Then Exit Sub
            If IsNothing(dtDtl17) Then Exit Sub
            If dtDtl17.Rows.Count < 1 Then Exit Sub

            Dim intLoop As Integer
            Dim strMainID As String

            ' -- Column Heading -------------------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td noWrap width='10%' rowspan='2' colspan='2' align='center' valign='middle' class='silver BorderLeft BorderRightWhite BorderBottom questext2 SmallCaps Bold'>Particulars</td>")
            Response.Write("<td noWrap colspan='2' width='40%' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite questext2 Bold'>Applicability</td>")
            Response.Write("<td noWrap colspan='3' width='50%' align='center' valign='middle' class='silver BorderRight BorderBottomWhite questext2 Bold'>Change Info</td>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td noWrap width='20%' align='center' valign='middle' class='silver BorderRightWhite BorderBottom questext2 Bold'>&nbsp;If Not Logged-in&nbsp;</td>")
            Response.Write("<td noWrap width='20%' align='center' valign='middle' class='silver BorderRightWhite BorderBottom questext2 Bold'>&nbsp;If Logged-in&nbsp;</td>")

            Response.Write("<td noWrap width='20%' align='center' valign='middle' class='silver BorderRightWhite BorderBottom questext2 Bold'>&nbsp;Caption&nbsp;</td>")
            Response.Write("<td noWrap width='30%' colspan='2' align='center' valign='middle' class='silver BorderRight BorderBottom questext2 Bold'>&nbsp;Link&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------------------


            ' -- Populate Data --------------------------------------------------------------------
            intLoop = 0
            While intLoop < dtDtl17.Rows.Count
                strMainID = Trim(dtDtl17.Rows(intLoop).Item("MainID"))

                Response.Write("<tr height='22px'>")
                Response.Write("<td noWrap width='10%' colspan='7' align='left' valign='bottom' class='yellow BorderLeft BorderRight BorderBottom questext2 SmallCaps Bold'>")
                Response.Write("&nbsp;" & Trim(dtDtl17.Rows(intLoop).Item("MainDescr")) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")

                Do While intLoop < dtDtl17.Rows.Count
                    If strMainID <> Trim(dtDtl17.Rows(intLoop).Item("MainID")) Then Exit Do

                    Response.Write("<tr>")
                    Response.Write("<td noWrap width='2%' class='BorderLeft BorderBottom questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='8%' class='BorderRight BorderBottom questext2'>")
                    Response.Write("&nbsp;" & Trim(dtDtl17.Rows(intLoop).Item("SubDescr")) & "&nbsp;")
                    Response.Write("<input type='hidden' id='hdMainID' name='hdMainID' value='" & Trim(dtDtl17.Rows(intLoop).Item("MainID")) & "' />")
                    Response.Write("<input type='hidden' id='hdMainDescr' name='hdMainDescr' value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("MainDescr")), "'", "&#39;") & "' />")

                    Response.Write("<input type='hidden' id='hdSubID' name='hdSubID' value='" & Trim(dtDtl17.Rows(intLoop).Item("SubID")) & "' />")
                    Response.Write("<input type='hidden' id='hdSubDescr' name='hdSubDescr' value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("SubDescr")), "'", "&#39;") & "' />")

                    Response.Write("<input type='hidden' id='hdCanChangeCaption' name='hdCanChangeCaption' value='" & Trim(dtDtl17.Rows(intLoop).Item("CanChangeCaption")) & "' />")
                    Response.Write("<input type='hidden' id='hdCanChangeURL' name='hdCanChangeURL' value='" & Trim(dtDtl17.Rows(intLoop).Item("CanChangeURL")) & "' />")
                    Response.Write("<input type='hidden' id='hdForm' name='hdForm' value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("Form")), "'", "&#39;") & "' />")
                    Response.Write("<input type='hidden' id='hdAddOnInfo' name='hdAddOnInfo' value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("AddOnInfo")), "'", "&#39;") & "' />")
                    Response.Write("</td>")
                    Response.Write("<td noWrap width='20%' align='center' class='BorderRight BorderBottom questext2'>")
                    Response.Write("<input type=checkbox id='chkIfNotLoggedIn' name='chkIfNotLoggedIn' value='1' " & IIf((intMode > 0 And Val(dtDtl17.Rows(intLoop).Item("IsApplicableIfNotLoggedIn")) > 0), " onclick='SetApplicability(" & intLoop & ")' ", " disabled ") & " " & IIf(Val(dtDtl17.Rows(intLoop).Item("ShowIfNotLoggedIn")) < 1, "", "checked") & " />")
                    Response.Write("</td>")
                    Response.Write("<td noWrap width='20%' align='center' class='BorderRight BorderBottom questext2'>")
                    Response.Write("<input type=checkbox id='chkIfLoggedIn' name='chkIfLoggedIn' value='1' " & IIf((intMode > 0 And Val(dtDtl17.Rows(intLoop).Item("IsApplicableIfLoggedIn")) > 0), " onclick='SetApplicability(" & intLoop & ")' ", " disabled ") & " " & IIf(Val(dtDtl17.Rows(intLoop).Item("ShowIfLoggedIn")) < 1, "", "checked") & " />")
                    Response.Write("</td>")

                    Response.Write("<td noWrap width='20%' align='left' class='BorderRight BorderBottom questext2'>")
                    Response.Write("<input id='txturSubDescr' name='txturSubDescr' type='text' maxLength='200' value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("urSubDescr")), "'", "&#39;") & "' " & IIf(intMode > 0 And Val(dtDtl17.Rows(intLoop).Item("CanChangeCaption")) > 0, "", " readonly ") & " class='InputBorder questext2' style='width:160px; " & IIf(Val(dtDtl17.Rows(intLoop).Item("ShowIfLoggedIn")) + Val(dtDtl17.Rows(intLoop).Item("ShowIfNotLoggedIn")) < 1 Or Val(dtDtl17.Rows(intLoop).Item("CanChangeCaption")) < 1, "visibility:hidden", "") & "; " & IIf(intMode > 0 And Val(dtDtl17.Rows(intLoop).Item("CanChangeCaption")) > 0, "", "color:silver") & "' />")
                    Response.Write("</td>")

                    Response.Write("<td noWrap width='20%' align='left' class='BorderBottom questext2'>")
                    Response.Write("<input type='text' id='txturForm' name='txturForm' maxLength='100' value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("urForm")), "'", "&#39;") & "' " & IIf(intMode > 0 And Val(dtDtl17.Rows(intLoop).Item("CanChangeURL")) > 0, "", " readonly ") & " class='InputBorder questext2' style='width:200px; " & IIf(Val(dtDtl17.Rows(intLoop).Item("ShowIfLoggedIn")) + Val(dtDtl17.Rows(intLoop).Item("ShowIfNotLoggedIn")) < 1 Or Val(dtDtl17.Rows(intLoop).Item("CanChangeURL")) < 1, "visibility:hidden", "") & "; " & IIf(intMode > 0 And Val(dtDtl17.Rows(intLoop).Item("CanChangeURL")) > 0, "", "color:silver") & "' />")
                    Response.Write("</td>")

                    Response.Write("<td noWrap width='10%' align='left' class='BorderRight BorderBottom questext2'>")
                    Response.Write("<img name='imgAddOnInfo' onclick=javascript:ChangeAddOnInfo(" & intLoop & ") alt='Change Add-on Information' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/info.gif' style='CURSOR: pointer; " & IIf(Val(dtDtl17.Rows(intLoop).Item("ShowIfLoggedIn")) + Val(dtDtl17.Rows(intLoop).Item("ShowIfNotLoggedIn")) < 1 Or Trim(dtDtl17.Rows(intLoop).Item("AddOnInfo")) = "", "visibility:hidden", "") & "' />")
                    Response.Write("<input type='hidden' id='hdurAddOnInfo' name='hdurAddOnInfo' value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("urAddOnInfo")), "'", "&#39;") & "' />")
                    Response.Write("</td>")

                    Response.Write("</tr>")

                    intLoop += 1
                Loop

            End While
            Response.Write("<tr><td noWrap colspan='7' class='FourPX'>&nbsp;</td></tr>")
            ' -------------------------------------------------------------------------------------

            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='4' align='left' valign='top' class=''>")
                Response.Write("<input type='button' name='btnResetHomePageNavigation' id='btnResetHomePageNavigation' class='InputButtonBorder XXSmall' style='width:100px; height:20px' onclick='javascript:ResetHomePageNavigation()' value='Load Defaults' />")
                Response.Write("&nbsp;</td>")
                Response.Write("<td noWrap colspan='3' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSaveHomePageNavigation' id='btnSaveHomePageNavigation' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:SaveHomePageNavigation()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub
        Private Function Save17HomePageNavigation() As Boolean
            Dim i As Integer
            Dim strQry As String
            Dim blnToBeAdded As Boolean
            Dim ds00 As DataSet

            ' ================ Save Navigation Setting =============================================================
            For i = 0 To dtDtl17.Rows.Count - 1
                ' -- If Row present in UserData ----------------------
                strQry = " Select * from userData22 " & _
                    " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                    "           And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                    "           And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                ds00 = CommonFxn.GetData(strQry)
                ' ----------------------------------------------------
                blnToBeAdded = (Val(dtDtl17.Rows(i).Item("IsApplicableIfLoggedIn")) > 0 And Val(dtDtl17.Rows(i).Item("ShowIfLoggedIn")) < 1) _
                            Or (Val(dtDtl17.Rows(i).Item("IsApplicableIfNotLoggedIn")) > 0 And Val(dtDtl17.Rows(i).Item("ShowIfNotLoggedIn")) < 1) _
                            Or (Val(dtDtl17.Rows(i).Item("CanChangeCaption")) > 0 And Trim(dtDtl17.Rows(i).Item("urSubDescr")) <> "" And Trim(dtDtl17.Rows(i).Item("urSubDescr")) <> Trim(dtDtl17.Rows(i).Item("SubDescr"))) _
                            Or (Val(dtDtl17.Rows(i).Item("CanChangeURL")) > 0 And Trim(dtDtl17.Rows(i).Item("urForm")) <> "" And Trim(dtDtl17.Rows(i).Item("urForm")) <> Trim(dtDtl17.Rows(i).Item("Form"))) _
                            Or (Trim(dtDtl17.Rows(i).Item("AddOnInfo")) <> "" And Trim(dtDtl17.Rows(i).Item("urAddOnInfo")) <> "" And Trim(dtDtl17.Rows(i).Item("urAddOnInfo")) <> Trim(dtDtl17.Rows(i).Item("AddOnInfo")))
                If ds00.Tables(0).Rows.Count < 1 Then
                    If blnToBeAdded Then    ' Insert
                        strQry = " Insert into userData22 (GenID, MasterName, MainID, MainDescr, SubID, SubDescr, " & _
                            " numVal1, numVal2, Form, AddOnInfo, Priviledge) " & _
                             " Values('" & Trim(dtDtl17.Rows(i).Item("GenID")) & "', " & _
                             " '" & Replace(Trim(dtDtl17.Rows(i).Item("MasterName")), "'", "''") & "', " & _
                             " '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "', " & _
                             " '" & Replace(Trim(dtDtl17.Rows(i).Item("MainDescr")), "'", "''") & "', " & _
                             " '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "', " & _
                             " " & IIf(Trim(dtDtl17.Rows(i).Item("urSubDescr")) = "" Or Trim(dtDtl17.Rows(i).Item("urSubDescr")) = Trim(dtDtl17.Rows(i).Item("SubDescr")), "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urSubDescr")), "'", "''") & "'") & ", " & _
                             " " & ((Val(dtDtl17.Rows(i).Item("CanChangeCaption")) * 10) + Val(dtDtl17.Rows(i).Item("CanChangeURL"))) & ", " & _
                             " " & ((Val(dtDtl17.Rows(i).Item("ShowIfLoggedIn")) * 10) + Val(dtDtl17.Rows(i).Item("ShowIfNotLoggedIn"))) & ", " & _
                             " " & IIf(Trim(dtDtl17.Rows(i).Item("urForm")) = "", "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urForm")), "'", "''") & "'") & ", " & _
                             " " & IIf(Trim(dtDtl17.Rows(i).Item("urAddOnInfo")) = "", "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urAddOnInfo")), "'", "''") & "'") & ", " & _
                             " " & Val(dtDtl17.Rows(i).Item("Priviledge")) & ") "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert Navigation Settings for " & Trim(dtDtl17.Rows(i).Item("MainDescr")) & " - " & Trim(dtDtl17.Rows(i).Item("SubDescr")) & ".")
                            Return False
                        End If
                    End If
                Else
                    If blnToBeAdded Then    ' Update
                        strQry = " Update userData22 set " & _
                             " SubDescr = " & IIf(Trim(dtDtl17.Rows(i).Item("urSubDescr")) = "" Or Trim(dtDtl17.Rows(i).Item("urSubDescr")) = Trim(dtDtl17.Rows(i).Item("SubDescr")), "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urSubDescr")), "'", "''") & "'") & ", " & _
                             " numVal1 = " & ((Val(dtDtl17.Rows(i).Item("CanChangeCaption")) * 10) + Val(dtDtl17.Rows(i).Item("CanChangeURL"))) & ", " & _
                             " numVal2 = " & ((Val(dtDtl17.Rows(i).Item("ShowIfLoggedIn")) * 10) + Val(dtDtl17.Rows(i).Item("ShowIfNotLoggedIn"))) & ", " & _
                             " Form = " & IIf(Trim(dtDtl17.Rows(i).Item("urForm")) = "", "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urForm")), "'", "''") & "'") & ", " & _
                             " AddOnInfo = " & IIf(Trim(dtDtl17.Rows(i).Item("urAddOnInfo")) = "", "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urAddOnInfo")), "'", "''") & "'") & " " & _
                             " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                             "      And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                             "      And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Navigation Settings for " & Trim(dtDtl17.Rows(i).Item("MainDescr")) & " - " & Trim(dtDtl17.Rows(i).Item("SubDescr")) & ".")
                            Return False
                        End If
                    Else
                        strQry = " Delete userData22 " & _
                             " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                             "      And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                             "      And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Navigation Settings for " & Trim(dtDtl17.Rows(i).Item("MainDescr")) & " - " & Trim(dtDtl17.Rows(i).Item("SubDescr")) & ".")
                            Return False
                        End If
                    End If
                End If
            Next
            ' ======================================================================================================

            Return True
        End Function
        Private Function Get17HomePageNavigation() As Boolean
            Dim arr(), arrRow() As String
            Dim intCounter As Integer
            Dim drDtl() As DataRow

            If Trim(Request("hdSaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdSaveDtl")), "|~!")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 6 Then ReDim Preserve arr(6)
                drDtl = dtDtl17.Select("MainID='" & Trim(arr(0)) & "' And SubID='" & Trim(arr(1)) & "' ")

                If drDtl.Length > 0 Then

                    drDtl(0).Item("ShowIfNotLoggedIn") = IIf(drDtl(0).Item("IsApplicableIfNotLoggedIn") > 0 And Val(arr(2)) > 0, 1, 0)
                    drDtl(0).Item("ShowIfLoggedIn") = IIf(drDtl(0).Item("IsApplicableIfLoggedIn") > 0 And Val(arr(3)) > 0, 1, 0)

                    If (drDtl(0).Item("ShowIfNotLoggedIn") + drDtl(0).Item("ShowIfLoggedIn")) > 0 _
                            And drDtl(0).Item("CanChangeCaption") > 0 And Trim(arr(4)) <> Trim(drDtl(0).Item("SubDescr")) Then
                        drDtl(0).Item("urSubDescr") = Trim(arr(4))
                    Else
                        drDtl(0).Item("urSubDescr") = Trim(drDtl(0).Item("SubDescr"))
                    End If

                    If (drDtl(0).Item("ShowIfNotLoggedIn") + drDtl(0).Item("ShowIfLoggedIn")) > 0 _
                            And drDtl(0).Item("CanChangeURL") > 0 And Trim(arr(5)) <> Trim(drDtl(0).Item("Form")) Then
                        drDtl(0).Item("urForm") = Trim(arr(5))
                    Else
                        drDtl(0).Item("urForm") = ""
                    End If

                    If (drDtl(0).Item("ShowIfNotLoggedIn") + drDtl(0).Item("ShowIfLoggedIn")) > 0 _
                            And Trim(drDtl(0).Item("AddOnInfo")) <> "" And Trim(arr(6)) <> Trim(drDtl(0).Item("AddOnInfo")) Then
                        drDtl(0).Item("urAddOnInfo") = Trim(arr(6))
                    Else
                        drDtl(0).Item("urAddOnInfo") = ""
                    End If

                    Get17HomePageNavigation = True
                End If
            Next
        End Function
        Private Function Delete17HomePageNavigation() As Boolean
            Dim strQry As String

            ' ================ Delete Navigation Setting ===========================================================
            strQry = " Delete userData22 Where GenID = '21' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not reset Navigation Settings.")
                Return False
            End If
            ' ======================================================================================================

            Return True
        End Function
#End Region

#Region " 20 - Home Page Contents "
        Public Sub Display20HomePageContent()
            If Val(strConfigID) <> 20 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' =========== About The Company =======================================================================
            Response.Write("<tr>")
            Response.Write("<td align='left' class='' colspan='2' nowrap='nowrap'>")
            Response.Write("<iframe id='frameEditor' src='../../HTMLEditor/Editor.html'  scrolling='yes' height='400' width='100%' frameborder='0' ></iframe>")
            ''Response.Write("<textarea id='ckeditorTextArea' class='ckeditor' ></textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' =====================================================================================================

            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='2' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSaveHomePageContent' id='btnSaveHomePageContent' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:SaveHomePageContent()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            Response.Write("<tr><td noWrap colspan='2' class='FourPX'>")
            Response.Write("<textarea id='txtCompanyDescrText' name='txtCompanyDescrText' style='visibility:hidden; position:absolute; top:0px; left:0px' ></textarea>")
            Response.Write("<textarea id='txtCompanyDescrHTML' name='txtCompanyDescrHTML' style='visibility:hidden; position:absolute; top:0px; left:0px' >" & dtHdr.Rows(0).Item("CompanyDescr") & "</textarea>")
            Response.Write("</td></tr>")

            Response.Write("</table>")
        End Sub
#End Region

#Region " 35 - Team Structure "
        Public Sub Display35RolesNResponsibilities()
            If Val(strConfigID) <> 35 Then Exit Sub
            If IsNothing(dtDtl17) Then Exit Sub
            If dtDtl17.Rows.Count < 1 Then Exit Sub

            Dim intLoop As Integer
            Dim strMainID As String
            Dim blnExpand, blnIsChanged, blnIsApplicable As Boolean

            ' -- Column Heading -------------------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' -------------------------------------------------------------------------------------

            ' -- Populate Data --------------------------------------------------------------------
            intLoop = 0
            While intLoop < dtDtl17.Rows.Count
                strMainID = Trim(dtDtl17.Rows(intLoop).Item("MainID"))
                blnIsChanged = dtDtl17.Select("MainID = '" & strMainID & "' And (IsApplicable <> numVal1 Or urFieldName <> '')").Length > 0

                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='yellow GroupBorderLeft GroupBorderTop'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgMain" & strMainID & "' id='exImgMain" & strMainID & "' />")
                Response.Write("</td>")
                Response.Write("<td noWrap width='8%' colspan='1' align='left' valign='middle' class='yellow GroupBorderTop'>")
                Response.Write("&nbsp;<a id='Department' class='questions SmallCaps " & IIf(blnIsChanged, "Bold", "") & "' " _
                    & " href='javascript:ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)'>")
                Response.Write("" & Trim(dtDtl17.Rows(intLoop).Item("ModuleName")) & "</a>&nbsp;")
                Response.Write("</td>")

                Response.Write("<td id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                    & " style='display: " & IIf(blnExpand, "", "none") & "' " _
                    & " noWrap width='89%' colspan='4' align='left' valign='middle' class='yellow BorderLeft GroupBorderTop questext2'>")
                Response.Write("&nbsp;Applicable&nbsp;</td>")

                Response.Write("<td id='exMain" & strMainID & "Not' name='exMain" & strMainID & "Not' " _
                    & " style='display: " & IIf(blnExpand, "none", "") & "' " _
                    & " noWrap width='89%' colspan='4' align='left' valign='middle' class='yellow GroupBorderTop questext2'>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                    & " style='display: " & IIf(blnExpand, "", "none") & "' " _
                    & " noWrap width='1%' align='left' valign='middle' class='yellow GroupBorderRight GroupBorderTop'>")
                If blnIsChanged Then
                    Response.Write("<a class='questions' href='javascript:ResetLoadDefault(" & Chr(34) & strMainID & "" & Chr(34) & ")'>")
                    Response.Write("Load Default</a>")
                End If
                Response.Write("&nbsp;</td>")
                Response.Write("<td id='exMain" & strMainID & "Not' name='exMain" & strMainID & "Not' " _
                    & " style='display: " & IIf(blnExpand, "none", "") & "' " _
                    & " noWrap width='1%' align='left' valign='middle' class='yellow GroupBorderRight GroupBorderTop'>")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")

                Do While intLoop < dtDtl17.Rows.Count
                    If strMainID <> Trim(dtDtl17.Rows(intLoop).Item("MainID")) Then Exit Do

                    blnIsApplicable = Val(dtDtl17.Rows(intLoop).Item("IsApplicable")) > 0
                    Response.Write("<tr id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                        & " style='display: " & IIf(blnExpand, "", "none") & "'>")
                    Response.Write("<td noWrap width='1%' valign='middle' class='GroupBorderLeft BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='8%' valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("&nbsp;" & Trim(dtDtl17.Rows(intLoop).Item("FieldName")) & "&nbsp;")
                    Response.Write("<input type='hidden' id='hdMainID' name='hdMainID' value='" & Trim(dtDtl17.Rows(intLoop).Item("MainID")) & "' />")
                    Response.Write("<input type='hidden' id='hdSubID' name='hdSubID' value='" & Trim(dtDtl17.Rows(intLoop).Item("SubID")) & "' />")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' width='2%' class='BorderTop questext2'>")
                    Response.Write("&nbsp;<input type=checkbox id='chkIsApplicable' name='chkIsApplicable' value='1' " _
                        & " " & IIf((intMode > 0), " onclick='SetTeamName(" & intLoop & ")' ", " disabled ") & " " _
                        & " " & IIf(blnIsApplicable, "checked", "") & " />")
                    Response.Write("</td>")
                    Response.Write("<td nowrap colspan='4' width='90%' valign='middle' class='GroupBorderRight BorderTop questext2'>")
                    Response.Write("<input id='txturFieldName' name='txturFieldName' type='text' maxLength='200' " _
                        & " value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("urFieldName")), "'", "&#39;") & "' " _
                        & " " & IIf(intMode > 0 And blnIsApplicable, "", " readonly ") & " " _
                        & " class='InputBorder questext2' " _
                        & " style='width:96%;" & IIf(blnIsApplicable, "", "visibility:hidden;") & "' />")
                    Response.Write("</td>")

                    Response.Write("</tr>")

                    intLoop += 1
                Loop
            End While
            Response.Write("<tr><td noWrap colspan='7' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")
            ' -------------------------------------------------------------------------------------

            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='4' align='left' valign='top' class=''>")
                Response.Write("<input type='button' name='btnResetRolesNResponsibilities' id='btnResetRolesNResponsibilities' class='InputButtonBorder XXSmall' style='width:100px; height:20px' onclick='javascript:Reset35RolesNResponsibilities()' value='Load Defaults' />")
                Response.Write("&nbsp;</td>")
                Response.Write("<td noWrap colspan='3' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSaveRolesNResponsibilities' id='btnSaveRolesNResponsibilities' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:Save35RolesNResponsibilities()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub
        Private Function Save35RolesNResponsibilities() As Boolean
            Dim i As Integer
            Dim strQry As String
            Dim ds00 As DataSet

            ' ================ Save Code Configuration Setting =====================================================
            For i = 0 To dtDtl17.Rows.Count - 1
                ' -- If Row present in UserData ----------------------
                strQry = " Select MainID, SubID from userData22 " & _
                    " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                    "           And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                    "           And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "'"
                ds00 = CommonFxn.GetData(strQry)
                ' ----------------------------------------------------
                If ds00.Tables(0).Rows.Count < 1 Then
                    strQry = " Insert into userData22 (GenID, MasterName, MainID, MainDescr, SubID, SubDescr, " & _
                        " numVal1, numVal2, Form, AddOnInfo, Priviledge) " & _
                        " Values('" & Trim(dtDtl17.Rows(i).Item("GenID")) & "', " & _
                        " '" & Replace(Trim(dtDtl17.Rows(i).Item("MasterName")), "'", "''") & "', " & _
                        " '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "', " & _
                        " '" & Replace(Trim(dtDtl17.Rows(i).Item("ModuleName")), "'", "''") & "', " & _
                        " '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "', " & _
                        " " & IIf(Trim(dtDtl17.Rows(i).Item("urFieldName")) = "" Or Trim(dtDtl17.Rows(i).Item("urFieldName")) = Trim(dtDtl17.Rows(i).Item("FieldName")), "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urFieldName")), "'", "''") & "'") & ", " & _
                        " " & Val(dtDtl17.Rows(i).Item("IsApplicable")) & ", " & _
                        " " & Val(dtDtl17.Rows(i).Item("numVal2")) & ", " & _
                        " '" & Replace(Trim(dtDtl17.Rows(i).Item("Form")), "'", "''") & "', " & _
                        " '" & Replace(Trim(dtDtl17.Rows(i).Item("AddOnInfo")), "'", "''") & "', " & _
                        " 0) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert " & Trim(dtDtl17.Rows(i).Item("MasterName")) & " for " & Trim(dtDtl17.Rows(i).Item("ModuleName")) & " - " & Trim(dtDtl17.Rows(i).Item("FieldName")) & ".")
                        Return False
                    End If
                Else                ' Update
                    strQry = " Update userData22 set " & _
                        " SubDescr = " & IIf(Trim(dtDtl17.Rows(i).Item("urFieldName")) = "" Or Trim(dtDtl17.Rows(i).Item("urFieldName")) = Trim(dtDtl17.Rows(i).Item("FieldName")), "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urFieldName")), "'", "''") & "'") & ", " & _
                        " numVal1 = " & Val(dtDtl17.Rows(i).Item("IsApplicable")) & ", " & _
                        " numVal2 = " & Val(dtDtl17.Rows(i).Item("numVal2")) & ", " & _
                        " Form = '" & Replace(Trim(dtDtl17.Rows(i).Item("Form")), "'", "''") & "', " & _
                        " AddOnInfo = '" & Replace(Trim(dtDtl17.Rows(i).Item("AddOnInfo")), "'", "''") & "' " & _
                        " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                        "      And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                        "      And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not update " & Trim(dtDtl17.Rows(i).Item("MasterName")) & " for " & Trim(dtDtl17.Rows(i).Item("ModuleName")) & " - " & Trim(dtDtl17.Rows(i).Item("FieldName")) & ".")
                        Return False
                    End If
                End If
            Next
            ' ======================================================================================================

            Return True
        End Function
        Private Function Get35RolesNResponsibilities() As Boolean
            Dim arr(), arrRow() As String
            Dim intCounter As Integer
            Dim drDtl() As DataRow

            If Trim(Request("hdSaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdSaveDtl")), "|~!")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 4 Then ReDim Preserve arr(3)
                drDtl = dtDtl17.Select("MainID='" & Trim(arr(0)) & "' And SubID='" & Trim(arr(1)) & "'")

                If drDtl.Length > 0 Then
                    drDtl(0).Item("IsApplicable") = IIf(Val(arr(2)) > 0, 1, 0)
                    If Trim(arr(3)) <> Trim(drDtl(0).Item("FieldName")) Then
                        drDtl(0).Item("urFieldName") = Trim(arr(3))
                    End If
                    Get35RolesNResponsibilities = True
                End If
            Next
        End Function
        Private Function Delete35RolesNResponsibilities() As Boolean
            Dim strQry, strMainID As String

            strMainID = Trim(Request("hdGroupMainID"))
            ' ================ Delete Code Configuraton Setting ====================================================
            strQry = " Delete userData22 Where GenID = '" & Trim(strConfigSubID) & "' "
            If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & Trim(strMainID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not reset Code Configuraton Settings.")
                Return False
            End If
            ' ======================================================================================================

            Return True
        End Function
#End Region

#Region " 77 - Code Configuration "
        Public Sub Display77CodeConfiguration()
            If Val(strConfigID) <> 77 Then Exit Sub
            If IsNothing(dtDtl17) Then Exit Sub
            If dtDtl17.Rows.Count < 1 Then Exit Sub

            Dim intLoop, intFldLoop As Integer
            Dim strMainID, strFldNameSuffix As String
            Dim IsFeedable, blnExpand, blnIsChanged As Boolean
            Dim drFld() As DataRow

            ' -- Column Heading -------------------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' -------------------------------------------------------------------------------------

            ' -- Populate Data --------------------------------------------------------------------
            intLoop = 0
            While intLoop < dtDtl17.Rows.Count
                strMainID = Trim(dtDtl17.Rows(intLoop).Item("MainID"))
                blnIsChanged = dtDtl17.Select("MainID = '" & strMainID & "' And (urFieldName <> '' Or IsFeedable = 0)").Length > 0

                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap width='2%' align='right' valign='middle' class='yellow GroupBorderLeft GroupBorderTop'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgMain" & strMainID & "' id='exImgMain" & strMainID & "' />")
                Response.Write("</td>")
                Response.Write("<td noWrap width='98%' colspan='5' align='left' valign='middle' class='yellow GroupBorderTop'>")
                Response.Write("&nbsp;<a id='Department' class='questions SmallCaps " & IIf(blnIsChanged, "Bold", "") & "' " _
                    & " href='javascript:ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)'>")
                Response.Write("" & Trim(dtDtl17.Rows(intLoop).Item("ModuleName")) & "</a>&nbsp;")
                Response.Write("</td>")

                Response.Write("<td id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                    & " style='display: " & IIf(blnExpand, "", "none") & "' " _
                    & " noWrap width='1%' align='left' valign='middle' class='yellow GroupBorderRight GroupBorderTop'>")
                If blnIsChanged Then
                    Response.Write("<a class='questions' href='javascript:ResetLoadDefault(" & Chr(34) & strMainID & "" & Chr(34) & ")'>")
                    Response.Write("Load Default</a>")
                End If
                Response.Write("&nbsp;</td>")
                Response.Write("<td id='exMain" & strMainID & "Not' name='exMain" & strMainID & "Not' " _
                    & " style='display: " & IIf(blnExpand, "none", "") & "' " _
                    & " noWrap width='1%' align='left' valign='middle' class='yellow GroupBorderRight GroupBorderTop'>")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")

                Do While intLoop < dtDtl17.Rows.Count
                    If strMainID <> Trim(dtDtl17.Rows(intLoop).Item("MainID")) Then Exit Do

                    IsFeedable = Val(dtDtl17.Rows(intLoop).Item("IsFeedable")) > 0
                    Response.Write("<tr id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                        & " style='display: " & IIf(blnExpand, "", "none") & "'>")
                    Response.Write("<td noWrap width='2%' valign='middle' class='GroupBorderLeft BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='8%' valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("&nbsp;" & Trim(dtDtl17.Rows(intLoop).Item("FieldName")) & "&nbsp;")
                    Response.Write("<input type='hidden' id='hdMainID' name='hdMainID' value='" & Trim(dtDtl17.Rows(intLoop).Item("MainID")) & "' />")
                    Response.Write("<input type='hidden' id='hdSubID' name='hdSubID' value='" & Trim(dtDtl17.Rows(intLoop).Item("SubID")) & "' />")
                    Response.Write("</td>")
                    Response.Write("<td nowrap colspan='4' width='88%' valign='middle' class='GroupBorder BorderTop questext2'>")

                    ' ------------------------ Added By Amit Tiwari on 19-Dec-2014 for generating autogenerated style code Start

                    If (dtDtl17.Rows(intLoop).Item("MainID") = "92" AndAlso dtDtl17.Rows(intLoop).Item("GenID") = "72") Then
                        Response.Write("<input id='txturFieldName' name='txturFieldName' type='text' maxLength='2' value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("urFieldName")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:100%;' />")
                    Else
                        Response.Write("<input id='txturFieldName' name='txturFieldName' type='text' maxLength='200' value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("urFieldName")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:100%;' />")
                    End If

                    ' ------------------------ Added By Amit Tiwari on 19-Dec-2014 for generating autogenerated style code End

                    Response.Write("</td>")

                    Response.Write("<td nowrap align='right' valign='middle' width='2%' class='BorderLeft GroupBorderRight BorderTop questext2'>")
                    Response.Write("&nbsp;<input type=checkbox id='chkIsFeedable' name='chkIsFeedable' value='1' " & IIf((intMode > 0), " onclick='SetCodeConfigFormula(" & intLoop & ", false)' ", " disabled ") & " " & IIf(IsFeedable, "checked", "") & " />")
                    Response.Write("&nbsp;<a class='questions' href='javascript:SetCodeConfigFormula(" & intLoop & ", true)'>Feedable</a>&nbsp;")
                    Response.Write("</td>")
                    Response.Write("</tr>")

                    strFldNameSuffix = dtDtl17.Rows(intLoop).Item("SubID")
                    drFld = dtFld77.Select("MainID = '" & dtDtl17.Rows(intLoop).Item("SubID") & "'")

                    ' ---- Start Sr. No. ------------------------------
                    Response.Write("<tr id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                        & " style='display: " & IIf(blnExpand, "", "none") & "'>")
                    Response.Write("<td noWrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                        & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                        & " width='10%' colspan='2' valign='top' class='GroupBorderLeft BorderRight questext2'>&nbsp;</td>")
                    Response.Write("<td nowrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                        & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                        & " colspan='1' width='2%' valign='middle' class='GroupBorder BorderTop questext2'>&nbsp;Start Sr. No.&nbsp;</td>")
                    Response.Write("<td nowrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                        & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                        & " colspan='1' width='42%' align='left' valign='middle' class='BorderTop questext2'>")
                    Response.Write("<input id='txtStartSrNo' name='txtStartSrNo' type='text' maxLength='10' value='" & Format(dtDtl17.Rows(intLoop).Item("StartSrNo"), "0") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:80px; text-align: right;' />")
                    Response.Write("</td>")
                    ' ---- End - Start Sr. No. ------------------------

                    ' ----- Sr. No. Prefix Added by Mohit on 01 May 2015 to support  (Montrose)
                    Response.Write("<td nowrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                       & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                       & " colspan='1' width='2%' valign='middle' class='GroupBorder BorderTop questext2'>&nbsp;Sr. No. Prefix&nbsp;</td>")
                    Response.Write("<td nowrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                        & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                        & " colspan='1' width='42%' align='left' valign='middle' class='BorderTop questext2'>")
                    Response.Write("<input id='txtSrNoPrefix' name='txtSrNoPrefix' type='text' maxLength='10' value='" & Trim(dtDtl17.Rows(intLoop).Item("SrNoPrefix")) & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:80px; text-align: right;' />")
                    Response.Write("</td>")

                    Response.Write("<td nowrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                        & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                        & " align='right' valign='middle' width='2%' class='BorderLeft GroupBorderRight'>&nbsp;</td>")
                    Response.Write("</tr>")


                    ' ---- Series for ---------------------------------
                    Response.Write("<tr id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                        & " style='display: " & IIf(blnExpand, "", "none") & "'>")
                    Response.Write("<td noWrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                        & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                        & " width='10%' colspan='2' valign='top' class='GroupBorderLeft BorderRight questext2'>&nbsp;</td>")
                    Response.Write("<td nowrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                        & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                        & " colspan='1' width='2%' valign='top' class='GroupBorder BorderTop questext2'>&nbsp;Series Format&nbsp;</td>")
                    Response.Write("<td nowrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                        & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                        & " colspan='3' width='86%' valign='top' class='GroupBorder BorderTop questext2'>")
                    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                    Response.Write("<tr class='silver'>")
                    Response.Write("<td nowrap colspan='2' width='98%' align='left' class='Bold XXSmall'>&nbsp;Reset Series&nbsp;</td>")
                    Response.Write("<td width='1%' align='center' class='BorderLeftWhite Bold XXSmall'>&nbsp;Show&nbsp;</td>")
                    Response.Write("<td width='1%' class='BorderLeftWhite Bold XXSmall'>&nbsp;Seq&nbsp;</td>")
                    Response.Write("<td width='1%' class='BorderLeftWhite Bold XXSmall'>&nbsp;Sep&nbsp;</td>")
                    Response.Write("</tr>")
                    For intFldLoop = 0 To drFld.Length - 1
                        Response.Write("<tr>")
                        Response.Write("<td nowrap width='1%' align='right' class='questext2'>&nbsp;")
                        Response.Write("<input type=checkbox id='chkSeriesFor" & strFldNameSuffix & "' name='chkSeriesFor" & strFldNameSuffix & "' value='1' " & IIf((intMode > 0), " onclick='SetCodeConfigFieldSelection(" & Chr(34) & strFldNameSuffix & Chr(34) & ", " & intFldLoop & ", false)' ", " disabled ") & " " & IIf(drFld(intFldLoop).Item("SeriesFor") > 0, "checked", "") & " />")
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='96%' class='BorderBottom questext2'>")
                        Response.Write("<a class='questext' href='javascript:SetCodeConfigFieldSelection(" & Chr(34) & strFldNameSuffix & Chr(34) & ", " & intFldLoop & ", true) '>" & drFld(intFldLoop).Item("FieldName") & "</a>&nbsp;")
                        Response.Write("<input type='hidden' id='hdFldSubID" & strFldNameSuffix & "' name='hdFldSubID" & strFldNameSuffix & "' value='" & Trim(drFld(intFldLoop).Item("SubID")) & "' />")
                        Response.Write("</td>")
                        Response.Write("<td width='1%' class='BorderBottom questext2'>")
                        Response.Write("&nbsp;<select name='cboSrNo" & strFldNameSuffix & "' id='cboSrNo" & strFldNameSuffix & "' class='InputText NinePX' style='Width: 50px%; " & IIf(drFld(intFldLoop).Item("SeriesFor") > 0, "", "visibility:hidden;") & "' " & IIf((intMode > 0), "", " disabled ") & ">")
                        Response.Write("<option value='0' " + IIf(drFld(intFldLoop).Item("SrFormat") = 0, " selected ", "") & ">Exclude</option>")
                        Response.Write("<option value='1' " + IIf(drFld(intFldLoop).Item("SrFormat") = 1, " selected ", "") & ">Prefix</option>")
                        Response.Write("<option value='2' " + IIf(drFld(intFldLoop).Item("SrFormat") = 2, " selected ", "") & ">Suffix</option>")
                        Response.Write("</select>")
                        Response.Write("</td>")
                        Response.Write("<td width='1%' align='center' class='BorderBottom questext2'>")
                        Response.Write("<input id='txtSeq" & strFldNameSuffix & "' name='txtSeq" & strFldNameSuffix & "' type='text' maxLength='10' value='" & Format(drFld(intFldLoop).Item("SeqNo"), "0") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:30px; text-align: right; " & IIf(drFld(intFldLoop).Item("SeriesFor") > 0, "", "visibility:hidden;") & "' />")
                        Response.Write("</td>")
                        Response.Write("<td width='1%' align='center' class='BorderBottom questext2'>")
                        Response.Write("<input id='txtSep" & strFldNameSuffix & "' name='txtSep" & strFldNameSuffix & "' type='text' maxLength='1' value='" & Trim(drFld(intFldLoop).Item("SepChar")) & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questext2' style='width:20px; text-align: center; " & IIf(drFld(intFldLoop).Item("SeriesFor") > 0, "", "visibility:hidden;") & "' />")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                    Next

                    Response.Write("</table>")
                    Response.Write("</td>")
                    Response.Write("<td nowrap id='exMainFeed" & strMainID & strFldNameSuffix & "' " _
                        & " style='display: " & IIf(IsFeedable, "none", "") & "' " _
                        & " align='right' valign='middle' width='2%' class='BorderLeft GroupBorderRight'>&nbsp;</td>")
                    Response.Write("</tr>")
                    ' ---- End - Series for  --------------------------

                    intLoop += 1
                Loop

            End While
            Response.Write("<tr><td noWrap colspan='7' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")
            ' -------------------------------------------------------------------------------------

            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='4' align='left' valign='top' class=''>")
                Response.Write("<input type='button' name='btnResetCodeConfiguration' id='btnResetCodeConfiguration' class='InputButtonBorder XXSmall' style='width:100px; height:20px' onclick='javascript:Reset77CodeConfiguration()' value='Load Defaults' />")
                Response.Write("&nbsp;</td>")
                Response.Write("<td noWrap colspan='3' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSaveCodeConfiguration' id='btnSaveCodeConfiguration' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:Save77CodeConfiguration()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub
        Private Function Save77CodeConfiguration() As Boolean
            Dim i As Integer
            Dim strQry As String
            Dim ds00 As DataSet

            ' ================ Save Code Configuration Setting =====================================================
            For i = 0 To dtDtl17.Rows.Count - 1
                ' -- If Row present in UserData ----------------------
                strQry = " Select * from userData22 " & _
                    " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                    "           And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                    "           And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                ds00 = CommonFxn.GetData(strQry)
                ' ----------------------------------------------------
                If ds00.Tables(0).Rows.Count < 1 Then
                    strQry = " Insert into userData22 (GenID, MasterName, MainID, MainDescr, SubID, SubDescr, " & _
                        " numVal1, numVal2, Form, AddOnInfo, Priviledge, MoreInfo) " & _
                        " Values('" & Trim(dtDtl17.Rows(i).Item("GenID")) & "', " & _
                        " '" & Replace(Trim(dtDtl17.Rows(i).Item("MasterName")), "'", "''") & "', " & _
                        " '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "', " & _
                        " '" & Replace(Trim(dtDtl17.Rows(i).Item("ModuleName")), "'", "''") & "', " & _
                        " '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "', " & _
                        " " & IIf(Trim(dtDtl17.Rows(i).Item("urFieldName")) = "" Or Trim(dtDtl17.Rows(i).Item("urFieldName")) = Trim(dtDtl17.Rows(i).Item("FieldName")), "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urFieldName")), "'", "''") & "'") & ", " & _
                        " " & Val(dtDtl17.Rows(i).Item("IsFeedable")) & ", " & _
                        " " & Val(dtDtl17.Rows(i).Item("StartSrNo")) & ", " & _
                        " '" & Replace(Trim(dtDtl17.Rows(i).Item("Form")), "'", "''") & "', " & _
                        " '" & Replace(Trim(dtDtl17.Rows(i).Item("CodeFormula")), "'", "''") & "', " & _
                        " '" & Replace(Trim(dtDtl17.Rows(i).Item("SrNoPrefix")), "'", "''") & "', " & _
                        " 0) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Insert Code Configuration Settings for " & Trim(dtDtl17.Rows(i).Item("MainDescr")) & " - " & Trim(dtDtl17.Rows(i).Item("SubDescr")) & ".")
                        Return False
                    End If
                Else                ' Update
                    strQry = " Update userData22 set " & _
                        " SubDescr = " & IIf(Trim(dtDtl17.Rows(i).Item("urFieldName")) = "" Or Trim(dtDtl17.Rows(i).Item("urFieldName")) = Trim(dtDtl17.Rows(i).Item("FieldName")), "null", "'" & Replace(Trim(dtDtl17.Rows(i).Item("urFieldName")), "'", "''") & "'") & ", " & _
                        " numVal1 = " & Val(dtDtl17.Rows(i).Item("IsFeedable")) & ", " & _
                        " numVal2 = " & Val(dtDtl17.Rows(i).Item("StartSrNo")) & ", " & _
                        " Form = '" & Replace(Trim(dtDtl17.Rows(i).Item("Form")), "'", "''") & "', " & _
                        " AddOnInfo = '" & Replace(Trim(dtDtl17.Rows(i).Item("CodeFormula")), "'", "''") & "', " & _
                        " MoreInfo = '" & Replace(Trim(dtDtl17.Rows(i).Item("SrNoPrefix")), "'", "''") & "' " & _
                        " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                        "      And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                        "      And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not update Code Configuration Settings for " & Trim(dtDtl17.Rows(i).Item("ModuleName")) & " - " & Trim(dtDtl17.Rows(i).Item("FieldName")) & ".")
                        Return False
                    End If
                End If
                If Not Save77CodeConfigurationFormula(Trim(dtDtl17.Rows(i).Item("SubID")), Val(dtDtl17.Rows(i).Item("IsFeedable")) > 0) Then
                    ErrorCode2Msg("Could not set Code Configuration Formula for " & Trim(dtDtl17.Rows(i).Item("ModuleName")) & " - " & Trim(dtDtl17.Rows(i).Item("FieldName")) & ".")
                    Return False
                End If
            Next
            ' ======================================================================================================

            CommonFxn.CodeGenerationLogic.UpdateFieldCaption()
            CommonFxn.CodeGenerationLogic.InitCodeLogic()
            Return True
        End Function
        Private Function Save77CodeConfigurationFormula(ByVal strMainID As String, ByVal IsFeedable As Boolean) As Boolean
            Dim j As Integer
            Dim strQry As String
            Dim ds00 As DataSet
            Dim drFld() As DataRow

            ' ================ If Feedable, no Formula to be saved =================================================
            If IsFeedable Then
                strQry = " Delete userData22 Where GenID = '73' And MainID = '" & Trim(strMainID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                Return True
            End If
            ' ======================================================================================================

            ' ================ Save Code Configuration Formula =====================================================
            drFld = dtFld77.Select("MainID = '" & strMainID & "'")
            For j = 0 To drFld.Length - 1
                ' -- If Row present in UserData ----------------------
                strQry = " Select * from userData22 " & _
                    " Where GenID = '73' And MainID = '" & Trim(strMainID) & "' " & _
                    "           And SubID = '" & Trim(drFld(j).Item("SubID")) & "' "
                ds00 = CommonFxn.GetData(strQry)
                ' ----------------------------------------------------
                If ds00.Tables(0).Rows.Count < 1 Then
                    strQry = " Insert into userData22 (GenID, MasterName, MainID, MainDescr, SubID, SubDescr, " & _
                        " numVal1, numVal2, Form, AddOnInfo, Priviledge) " & _
                        " Values('" & Trim(drFld(j).Item("GenID")) & "', " & _
                        " '" & Replace(Trim(drFld(j).Item("MasterName")), "'", "''") & "', " & _
                        " '" & Trim(drFld(j).Item("MainID")) & "', " & _
                        " '" & Replace(Trim(drFld(j).Item("FieldName")), "'", "''") & "', " & _
                        " '" & Trim(drFld(j).Item("SubID")) & "', " & _
                        " '" & Replace(Trim(drFld(j).Item("FieldID")), "'", "''") & "', " & _
                        " " & Val(drFld(j).Item("SeriesFor")) & ", " & _
                        " " & Val(drFld(j).Item("SrFormat")) & ", " & _
                        " '" & Replace(Trim(drFld(j).Item("Form")), "'", "''") & "', " & _
                        " '" & Replace(Trim(drFld(j).Item("SepChar")), "'", "''") & "', " & _
                        " " & Val(drFld(j).Item("SeqNo")) & " ) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                Else                ' Update
                    strQry = " Update userData22 set " & _
                        " numVal1 = " & Val(drFld(j).Item("SeriesFor")) & ", " & _
                        " numVal2 = " & Val(drFld(j).Item("SrFormat")) & ", " & _
                        " Priviledge = " & Val(drFld(j).Item("SeqNo")) & ", " & _
                        " Form = '" & Replace(Trim(drFld(j).Item("Form")), "'", "''") & "', " & _
                        " AddOnInfo = '" & Replace(Trim(drFld(j).Item("SepChar")), "'", "''") & "' " & _
                        " Where GenID = '" & Trim(drFld(j).Item("GenID")) & "' " & _
                        "      And MainID = '" & Trim(drFld(j).Item("MainID")) & "' " & _
                        "      And SubID = '" & Trim(drFld(j).Item("SubID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' ======================================================================================================

            Return True
        End Function
        Private Function Get77CodeConfiguration() As Boolean
            Dim arr(), arrRow() As String
            Dim intCounter As Integer
            Dim drDtl() As DataRow

            If Trim(Request("hdSaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdSaveDtl")), "|~!")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 7 Then ReDim Preserve arr(6)
                drDtl = dtDtl17.Select("MainID='" & Trim(arr(0)) & "' And SubID='" & Trim(arr(1)) & "' ")

                If drDtl.Length > 0 Then

                    drDtl(0).Item("IsFeedable") = IIf(Val(arr(2)) > 0, 1, 0)
                    If Trim(arr(3)) <> Trim(drDtl(0).Item("FieldName")) Then
                        drDtl(0).Item("urFieldName") = Trim(arr(3))
                    End If
                    drDtl(0).Item("StartSrNo") = System.Math.Max(1, Val(arr(4)))
                    drDtl(0).Item("SrNoPrefix") = Trim(arr(5))
                    drDtl(0).Item("CodeFormula") = Trim(arr(6))

                    Get77CodeConfigurationFormula(drDtl(0).Item("SubID"), Trim(arr(6)))
                    Get77CodeConfiguration = True
                End If
            Next
        End Function
        Private Function Get77CodeConfigurationFormula(ByVal strMainID As String, ByVal strFormula As String) As Boolean
            Dim arr(), arrFormula() As String
            Dim intFldLoop As Integer
            Dim drFld() As DataRow


            arrFormula = Split(strFormula, "|~|")
            If IsNothing(arrFormula) Then Return False

            For intFldLoop = 0 To arrFormula.Length - 1
                arr = Split(arrFormula(intFldLoop), "~|~")
                If arr.Length < 5 Then ReDim Preserve arr(4)
                drFld = dtFld77.Select("MainID='" & Trim(strMainID) & "' And SubID='" & Trim(arr(0)) & "' ")

                If drFld.Length > 0 Then
                    drFld(0).Item("SeriesFor") = IIf(Val(arr(1)) > 0, 1, 0)
                    drFld(0).Item("SrFormat") = Val(arr(2))
                    drFld(0).Item("SeqNo") = Val(arr(3))
                    drFld(0).Item("SepChar") = Trim(arr(4))

                    Get77CodeConfigurationFormula = True
                End If
            Next
        End Function
        Private Function Delete77CodeConfiguration() As Boolean
            Dim strQry, strMainID As String

            strMainID = Trim(Request("hdGroupMainID"))
            ' ================ Delete All Code Configuraton Setting ================================================
            If Trim(strMainID) = "" Then
                strQry = " Delete userData22 Where GenID in ('72') "
                If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & Trim(strMainID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not reset Code Configuraton Settings.")
                    Return False
                End If
                Return True
            End If
            ' ======================================================================================================

            ' ================ Delete Selective Code Configuraton Setting ==========================================
            strQry = " Delete userData22 " & _
                " Where GenID = '73' " & _
                "       And MainID in (Select SubID From sysData22 " & _
                "                           Where sysData22.GenID = '72' " & _
                "                                   And sysData22.MainID = '" & Trim(strMainID) & "' " & _
                "                                   And sysData22.SubID = userData22.MainID) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not reset Code Configuraton Settings.")
                Return False
            End If

            strQry = " Delete userData22 Where GenID = '72' And MainID = '" & Trim(strMainID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not reset Code Configuraton Settings.")
                Return False
            End If
            ' ======================================================================================================

            Return True
        End Function
#End Region

#Region " 78 - Caption Configuration "
        Public Sub Display78CaptionConfiguration()
            If Val(strConfigID) <> 78 Then Exit Sub
            If IsNothing(dtDtl17) Then Exit Sub
            If dtDtl17.Rows.Count < 1 Then Exit Sub

            Dim intLoop As Integer
            Dim strMainID As String
            Dim blnExpand, blnIsChanged As Boolean

            ' -- Column Heading -------------------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' -------------------------------------------------------------------------------------

            ' -- Populate Data --------------------------------------------------------------------
            intLoop = 0
            While intLoop < dtDtl17.Rows.Count
                strMainID = Trim(dtDtl17.Rows(intLoop).Item("MainID"))
                blnIsChanged = dtDtl17.Select("MainID = '" & strMainID & "' And urFieldName <> ''").Length > 0

                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='yellow GroupBorderLeft GroupBorderTop'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgMain" & strMainID & "' id='exImgMain" & strMainID & "' />")
                Response.Write("</td>")
                Response.Write("<td noWrap width='98%' colspan='5' align='left' valign='middle' class='yellow GroupBorderTop'>")
                Response.Write("&nbsp;<a id='Department' class='questions SmallCaps " & IIf(blnIsChanged, "Bold", "") & "' " _
                    & " href='javascript:ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)'>")
                Response.Write("" & Trim(dtDtl17.Rows(intLoop).Item("ModuleName")) & "</a>&nbsp;")
                Response.Write("</td>")

                Response.Write("<td id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                    & " style='display: " & IIf(blnExpand, "", "none") & "' " _
                    & " noWrap width='1%' align='left' valign='middle' class='yellow GroupBorderRight GroupBorderTop'>")
                If blnIsChanged Then
                    Response.Write("<a class='questions' href='javascript:ResetLoadDefault(" & Chr(34) & strMainID & "" & Chr(34) & ")'>")
                    Response.Write("Load Default</a>")
                End If
                Response.Write("&nbsp;</td>")
                Response.Write("<td id='exMain" & strMainID & "Not' name='exMain" & strMainID & "Not' " _
                    & " style='display: " & IIf(blnExpand, "none", "") & "' " _
                    & " noWrap width='1%' align='left' valign='middle' class='yellow GroupBorderRight GroupBorderTop'>")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")

                Do While intLoop < dtDtl17.Rows.Count
                    If strMainID <> Trim(dtDtl17.Rows(intLoop).Item("MainID")) Then Exit Do

                    Response.Write("<tr id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                        & " style='display: " & IIf(blnExpand, "", "none") & "'>")
                    Response.Write("<td noWrap width='2%' valign='top' class='GroupBorderLeft BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='8%' valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("&nbsp;" & Trim(dtDtl17.Rows(intLoop).Item("FieldName")) & "&nbsp;")
                    Response.Write("<input type='hidden' id='hdMainID' name='hdMainID' value='" & Trim(dtDtl17.Rows(intLoop).Item("MainID")) & "' />")
                    Response.Write("<input type='hidden' id='hdSubID' name='hdSubID' value='" & Trim(dtDtl17.Rows(intLoop).Item("SubID")) & "' />")
                    Response.Write("</td>")
                    Response.Write("<td nowrap colspan='7' width='88%' class='GroupBorderRight BorderTop questext2'>")
                    If Val(dtDtl17.Rows(intLoop).Item("MultiLine")) > 1 Then
                        Response.Write("<textarea id='txturFieldName' name='txturFieldName' " _
                            & " rows='" & Val(dtDtl17.Rows(intLoop).Item("MultiLine")) & "' class='inputNoBorder questext' style='width:96%' " _
                            & " " & IIf(intMode > 0, "", " readOnly ") & ">" _
                            & "" & Replace(Trim(dtDtl17.Rows(intLoop).Item("urFieldName")), "'", "&#39;") & "</textarea>")
                    Else
                        Response.Write("<input id='txturFieldName' name='txturFieldName' type='text' maxLength='200' " _
                            & " value='" & Replace(Trim(dtDtl17.Rows(intLoop).Item("urFieldName")), "'", "&#39;") & "' " _
                            & " " & IIf(intMode > 0, "", " readonly ") & " " _
                            & " class='InputBorder questext2' style='width:96%;' />")
                    End If
                    Response.Write("</td>")
                    Response.Write("</tr>")

                    If Trim(dtDtl17.Rows(intLoop).Item("AddOnInfo")) <> "" Then
                        Response.Write("<tr id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                            & " style='display: " & IIf(blnExpand, "", "none") & "'>")
                        Response.Write("<td noWrap width='2%' valign='top' class='GroupBorderLeft questext2'>&nbsp;</td>")
                        Response.Write("<td nowrap width='8%' valign='top' class='BorderRight questext2'>&nbsp;</td>")
                        Response.Write("<td nowrap colspan='7' width='88%' class='GroupBorderRight NinePX Italic'>")
                        Response.Write("<span style='color:silver'>" & Replace(Trim(dtDtl17.Rows(intLoop).Item("AddOnInfo")), "'", "&#39;") & "</span>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                    End If
                    intLoop += 1
                Loop

            End While
            Response.Write("<tr><td noWrap colspan='7' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")
            ' -------------------------------------------------------------------------------------

            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='4' align='left' valign='top' class=''>")
                Response.Write("<input type='button' name='btnResetCaptionConfiguration' id='btnResetCaptionConfiguration' class='InputButtonBorder XXSmall' style='width:100px; height:20px' onclick='javascript:Reset78CaptionConfiguration()' value='Load Defaults' />")
                Response.Write("&nbsp;</td>")
                Response.Write("<td noWrap colspan='3' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSaveCaptionConfiguration' id='btnSaveCaptionConfiguration' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:Save78CaptionConfiguration()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub
        Private Function Save78CaptionConfiguration() As Boolean
            Dim i As Integer
            Dim strQry As String
            Dim ds00 As DataSet

            ' ================ Save Code Configuration Setting =====================================================
            For i = 0 To dtDtl17.Rows.Count - 1
                ' -- If Row present in UserData ----------------------
                strQry = " Select * from userData22 " & _
                    " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                    "           And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                    "           And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                ds00 = CommonFxn.GetData(strQry)
                ' ----------------------------------------------------
                If ds00.Tables(0).Rows.Count < 1 Then
                    If Trim(dtDtl17.Rows(i).Item("urFieldName")) <> "" _
                            And Trim(dtDtl17.Rows(i).Item("urFieldName")) <> Trim(dtDtl17.Rows(i).Item("FieldName")) Then
                        strQry = " Insert into userData22 (GenID, MasterName, MainID, MainDescr, SubID, SubDescr, " & _
                            " numVal1, numVal2, Form, AddOnInfo, Priviledge) " & _
                            " Values('" & Trim(dtDtl17.Rows(i).Item("GenID")) & "', " & _
                            " '" & Replace(Trim(dtDtl17.Rows(i).Item("MasterName")), "'", "''") & "', " & _
                            " '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "', " & _
                            " '" & Replace(Trim(dtDtl17.Rows(i).Item("ModuleName")), "'", "''") & "', " & _
                            " '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "', " & _
                            " '" & Replace(Trim(dtDtl17.Rows(i).Item("urFieldName")), "'", "''") & "', " & _
                            " 0, 0, '', '', 0) "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert Code Configuration Settings for " & Trim(dtDtl17.Rows(i).Item("MainDescr")) & " - " & Trim(dtDtl17.Rows(i).Item("SubDescr")) & ".")
                            Return False
                        End If
                    End If
                Else                ' Update
                    If Trim(dtDtl17.Rows(i).Item("urFieldName")) <> "" _
                            And Trim(dtDtl17.Rows(i).Item("urFieldName")) <> Trim(dtDtl17.Rows(i).Item("FieldName")) Then
                        strQry = " Update userData22 set " & _
                            " SubDescr = '" & Replace(Trim(dtDtl17.Rows(i).Item("urFieldName")), "'", "''") & "' " & _
                            " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                            "      And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                            "      And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                    Else                ' Delete
                        strQry = " Delete userData22 " & _
                            " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                            "      And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                            "      And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                    End If
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not update Code Configuration Settings for " & Trim(dtDtl17.Rows(i).Item("ModuleName")) & " - " & Trim(dtDtl17.Rows(i).Item("FieldName")) & ".")
                        Return False
                    End If
                End If
            Next
            ' ======================================================================================================
            CommonFxn.CodeGenerationLogic.UpdateFieldCaption()
            CommonFxn.CodeGenerationLogic.InitCodeLogic()
            Return True
        End Function
        Private Function Get78CaptionConfiguration() As Boolean
            Dim arr(), arrRow() As String
            Dim intCounter As Integer
            Dim drDtl() As DataRow

            If Trim(Request("hdSaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdSaveDtl")), "|~!")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 3 Then ReDim Preserve arr(2)
                drDtl = dtDtl17.Select("MainID='" & Trim(arr(0)) & "' And SubID='" & Trim(arr(1)) & "' ")

                If drDtl.Length > 0 Then
                    If Trim(arr(2)) <> Trim(drDtl(0).Item("FieldName")) Then
                        drDtl(0).Item("urFieldName") = Trim(arr(2))
                    End If
                    Get78CaptionConfiguration = True
                End If
            Next
        End Function
        Private Function Delete78CaptionConfiguration() As Boolean
            Dim strQry, strMainID As String

            strMainID = Trim(Request("hdGroupMainID"))
            ' ================ Delete Code Configuraton Setting ====================================================
            strQry = " Delete userData22 Where GenID = '" & Trim(strConfigSubID) & "' "
            If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & Trim(strMainID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not reset Caption Configuraton Settings.")
                Return False
            End If
            ' ======================================================================================================

            Return True
        End Function
        Protected Sub btnPublish_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPublish.ServerClick

            ' -- Publish Captions ---------------------------------------
            If Not CommonFxn.CodeGenerationLogic.UpdateFieldCaption() Then
                ErrorCode2Msg("Could not update the system data.")
                Exit Sub
            End If
            ' ------------------------------------------------------------
        End Sub
#End Region

#Region " 79 - Rules & Policies "
        Public Sub Display79RulesNPolicies()
            If Val(strConfigID) <> 79 Then Exit Sub
            If IsNothing(dtDtl17) OrElse dtDtl17.Rows.Count < 1 Then Exit Sub

            Dim intLoop As Integer
            Dim strMainID, strValue As String
            Dim blnExpand, blnIsChanged As Boolean

            ' -- Column Heading -------------------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' -------------------------------------------------------------------------------------

            ' -- Populate Data --------------------------------------------------------------------
            intLoop = 0
            While intLoop < dtDtl17.Rows.Count
                strMainID = Trim(dtDtl17.Rows(intLoop).Item("MainID"))
                blnIsChanged = dtDtl17.Select("MainID = '" & strMainID & "' And urSelectedID <> SelectedID").Length > 0

                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='yellow GroupBorderLeft GroupBorderTop'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgMain" & strMainID & "' id='exImgMain" & strMainID & "' />")
                Response.Write("</td>")
                Response.Write("<td noWrap width='98%' colspan='4' align='left' valign='middle' class='yellow GroupBorderTop'>")
                Response.Write("&nbsp;<a id='Department' class='questions SmallCaps " & IIf(blnIsChanged, "Bold", "") & "' " _
                    & " href='javascript:ShowTree(" & Chr(34) & "Main" & strMainID & "" & Chr(34) & ", true)'>")
                Response.Write("" & Trim(dtDtl17.Rows(intLoop).Item("ModuleName")) & "</a>&nbsp;")
                Response.Write("</td>")

                Response.Write("<td id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                    & " style='display: " & IIf(blnExpand, "", "none") & "' " _
                    & " noWrap width='1%' align='left' valign='middle' class='yellow BorderRight GroupBorderTop'>")
                strValue = Trim(dtDtl17.Rows(intLoop).Item("MoreInfo"))
                If Trim(strValue) <> "" Then
                    strValue = "jsC1Window_Show(jRootPath+" & Chr(34) & "/" & strValue & "&OptionID=301086000" & Chr(34) & ", " _
                        & " " & Chr(34) & FrontObject.FixURL(Trim(dtDtl17.Rows(intLoop).Item("ModuleName")), False) & "..." & Chr(34) & ", " _
                        & " 1, true, true, 360, 240)"
                    Response.Write("<a class='AncHomePage' href='javascript:" & strValue & "' >")
                    Response.Write("more...</a>&nbsp;&nbsp;&nbsp;")
                End If
                Response.Write("&nbsp;</td>")

                Response.Write("<td id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                    & " style='display: " & IIf(blnExpand, "", "none") & "' " _
                    & " noWrap width='1%' align='left' valign='middle' class='yellow GroupBorderRight GroupBorderTop'>")
                If blnIsChanged Then
                    Response.Write("<a class='questions' href='javascript:ResetLoadDefault(" & Chr(34) & strMainID & "" & Chr(34) & ")'>")
                    Response.Write("Load Default</a>")
                End If
                Response.Write("&nbsp;</td>")

                Response.Write("<td id='exMain" & strMainID & "Not' name='exMain" & strMainID & "Not' " _
                    & " colspan='2' style='display: " & IIf(blnExpand, "none", "") & "' " _
                    & " noWrap width='1%' align='left' valign='middle' class='yellow GroupBorderRight GroupBorderTop'>")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")

                Do While intLoop < dtDtl17.Rows.Count
                    If strMainID <> Trim(dtDtl17.Rows(intLoop).Item("MainID")) Then Exit Do

                    Response.Write("<tr id='exMain" & strMainID & "' name='exMain" & strMainID & "' " _
                        & " style='display: " & IIf(blnExpand, "", "none") & "'>")
                    Response.Write("<td noWrap width='2%' valign='top' class='GroupBorderLeft BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='8%' valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("&nbsp;" & Trim(dtDtl17.Rows(intLoop).Item("FieldName")) & "&nbsp;")
                    Response.Write("<input type='hidden' id='hdMainID' name='hdMainID' value='" & Trim(dtDtl17.Rows(intLoop).Item("MainID")) & "' />")
                    Response.Write("<input type='hidden' id='hdSubID' name='hdSubID' value='" & Trim(dtDtl17.Rows(intLoop).Item("SubID")) & "' />")
                    Response.Write("</td>")
                    Response.Write("<td nowrap colspan='5' width='90%' class='GroupBorderRight BorderTop questext2'>")
                    strValue = FillHTMLCombo(dtDtl17.Rows(intLoop).Item("MainID") & dtDtl17.Rows(intLoop).Item("SubID"), _
                        dtDtl17.Rows(intLoop).Item("AddOnInfo"), _
                        dtDtl17.Rows(intLoop).Item("urSelectedID"), intLoop, intMode, "96%", _
                        dtDtl17.Rows(intLoop).Item("urSelectedID") <> dtDtl17.Rows(intLoop).Item("SelectedID"))
                    Response.Write("" & strValue & "")
                    Response.Write("<input type='hidden' name='hdCbo' id='hdCbo' value='" & dtDtl17.Rows(intLoop).Item("urSelectedID") & "' />")
                    Response.Write("</td>")
                    Response.Write("</tr>")

                    intLoop += 1
                Loop

            End While
            Response.Write("<tr><td noWrap colspan='7' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")
            ' -------------------------------------------------------------------------------------

            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='4' align='left' valign='top' class=''>")
                Response.Write("<input type='button' name='btnResetRulesNPolicies' id='btnResetRulesNPolicies' class='InputButtonBorder XXSmall' style='width:100px; height:20px' onclick='javascript:Reset79RulesNPolicies()' value='Load Defaults' />")
                Response.Write("&nbsp;</td>")
                Response.Write("<td noWrap colspan='3' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='button' name='btnSaveRulesNPolicies' id='btnSaveRulesNPolicies' class='InputButtonBorder XXSmall' style='width:60px; height:20px' onclick='javascript:Save79RulesNPolicies()' value='Update' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub
        Public Function FillHTMLCombo(ByVal ComboName As String, ByVal ComboValueString As String, ByVal strSelectedValue As String, Optional ByVal ComboSr As Integer = 0, Optional ByVal EntryMode As Int16 = 2, Optional ByVal ComboWidth As String = "", Optional ByVal IsBold As Boolean = False) As String
            If Left(ComboValueString, 3) = "#$|" Then
                '  Load Data qith Query
            End If

            Dim iCbo As Integer
            Dim strCombo, arrCboVal(), arrCboItem() As String

            arrCboVal = Split(ComboValueString, "|")

            strCombo = "<SELECT class='InputNoBorder questext2' " _
                & " style='Font-Weight:" & IIf(IsBold, "Bold", "") & "; width:" & IIf(Trim(ComboWidth) = "", "100%", Trim(ComboWidth)) & "' " _
                & " name='cbo" & ComboName & "' id='cbo" & ComboName & "' " _
                & " onclick='SetComboValue(this.value, document.Form1.hdCbo, " & ComboSr & ")' " _
                & IIf(EntryMode > 0, "", " disabled ") & " >"
            For iCbo = 0 To arrCboVal.Length - 1
                arrCboItem = Split(arrCboVal(iCbo), "~")
                If arrCboItem.Length > 1 Then
                    strCombo &= "<option " & IIf(iCbo = 0 Or arrCboItem(0) = Trim(strSelectedValue), " selected ", " ") _
                        & " value='" & arrCboItem(0) & "'>" & arrCboItem(1) & "</OPTION>"
                End If
            Next
            strCombo &= "</select>"
            Return strCombo
        End Function
        Private Function Save79RulesNPolicies() As Boolean
            Dim i As Integer
            Dim strQry As String
            Dim ds00 As DataSet

            ' ================ Save Code Configuration Setting =====================================================
            For i = 0 To dtDtl17.Rows.Count - 1
                ' -- If Row present in UserData ----------------------
                strQry = " Select * from userData22 " & _
                    " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                    "           And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                    "           And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                ds00 = CommonFxn.GetData(strQry)
                ' ----------------------------------------------------
                If ds00.Tables(0).Rows.Count < 1 Then
                    If Val(dtDtl17.Rows(i).Item("urSelectedID")) <> Val(dtDtl17.Rows(i).Item("SelectedID")) Then
                        strQry = " Insert into userData22 (GenID, MasterName, MainID, MainDescr, SubID, SubDescr, " & _
                            " numVal1, numVal2, Form, AddOnInfo, Priviledge) " & _
                            " Values('" & Trim(dtDtl17.Rows(i).Item("GenID")) & "', " & _
                            " '" & Replace(Trim(dtDtl17.Rows(i).Item("MasterName")), "'", "''") & "', " & _
                            " '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "', " & _
                            " '" & Replace(Trim(dtDtl17.Rows(i).Item("ModuleName")), "'", "''") & "', " & _
                            " '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "', " & _
                            " '" & Replace(Trim(dtDtl17.Rows(i).Item("FieldName")), "'", "''") & "', " & _
                            " 1, " & Val(dtDtl17.Rows(i).Item("urSelectedID")) & ", '', '', 0) "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert Rules & Policies " & Trim(dtDtl17.Rows(i).Item("MainDescr")) & " - " & Trim(dtDtl17.Rows(i).Item("SubDescr")) & ".")
                            Return False
                        End If
                    End If
                Else                ' Update
                    If Val(dtDtl17.Rows(i).Item("urSelectedID")) <> Val(dtDtl17.Rows(i).Item("SelectedID")) Then
                        strQry = " Update userData22 set " & _
                            " numVal2 = '" & Val(dtDtl17.Rows(i).Item("urSelectedID")) & "' " & _
                            " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                            "      And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                            "      And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                    Else                ' Delete
                        strQry = " Delete userData22 " & _
                            " Where GenID = '" & Trim(dtDtl17.Rows(i).Item("GenID")) & "' " & _
                            "      And MainID = '" & Trim(dtDtl17.Rows(i).Item("MainID")) & "' " & _
                            "      And SubID = '" & Trim(dtDtl17.Rows(i).Item("SubID")) & "' "
                    End If
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not update Rules & Policies for " & Trim(dtDtl17.Rows(i).Item("ModuleName")) & " - " & Trim(dtDtl17.Rows(i).Item("FieldName")) & ".")
                        Return False
                    End If
                End If
            Next
            ' ======================================================================================================
            CommonFxn.CodeGenerationLogic.InitCodeLogic()
            Return True
        End Function
        Private Function Get79RulesNPolicies() As Boolean
            Dim arr(), arrRow() As String
            Dim intCounter As Integer
            Dim drDtl() As DataRow

            If Trim(Request("hdSaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdSaveDtl")), "|~!")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 3 Then ReDim Preserve arr(2)
                drDtl = dtDtl17.Select("MainID='" & Trim(arr(0)) & "' And SubID='" & Trim(arr(1)) & "' ")

                If drDtl.Length > 0 Then
                    If Val(arr(2)) <> Val(drDtl(0).Item("urSelectedID")) Then
                        drDtl(0).Item("urSelectedID") = Val(arr(2))
                    End If
                    Get79RulesNPolicies = True
                End If
            Next
        End Function
        Private Function Delete79RulesNPolicies() As Boolean
            Dim strQry, strMainID As String

            strMainID = Trim(Request("hdGroupMainID"))
            ' ================ Delete Code Configuraton Setting ====================================================
            strQry = " Delete userData22 Where GenID = '" & Trim(strConfigID) & "' "
            If Trim(strMainID) <> "" Then strQry &= " And MainID = '" & Trim(strMainID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not reset Caption Configuraton Settings.")
                Return False
            End If
            ' ======================================================================================================

            Return True
        End Function
#End Region

#Region " Save Data - 01, 02, 03, 09, 10, 20, 35, 77, 78, 79 "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strFieldList As String

            ' -- Save Home Page Navigation ------------------------------
            If Val(strConfigID) = 17 Then
                Get17HomePageNavigation()
                If Not Save17HomePageNavigation() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save Team Structure -------------------------------------
            If Val(strConfigID) = 35 Then
                Get35RolesNResponsibilities()
                If Not Save35RolesNResponsibilities() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save Code Configuraton ---------------------------------
            If Val(strConfigID) = 77 Then
                Get77CodeConfiguration()
                If Not Save77CodeConfiguration() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save Caption Configuraton -------------------------------
            If Val(strConfigID) = 78 Then
                Get78CaptionConfiguration()
                If Not Save78CaptionConfiguration() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save Rules & Policies -----------------------------------
            If Val(strConfigID) = 79 Then
                Get79RulesNPolicies()
                If Not Save79RulesNPolicies() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Get Form Values to Datatables ---------------------------
            GetFormValuesToDataTables()
            ' ------------------------------------------------------------

            ' == Build Field List =======================================================================================
            strFieldList = ""
            Select Case Val(strConfigID)
                Case 1              ' 01 - Default Values
                    strFieldList &= " PaddingDays = " & dtHdr.Rows(0).Item("PaddingDays") & ", " & _
                        " ExtensionPage = " & dtHdr.Rows(0).Item("ExtensionPage") & ", " & _
                        " CommissionProjDays = " & Val(dtHdr.Rows(0).Item("CommissionProjDays")) & ", " & _
                        " TnABackDateAcceptance = " & dtHdr.Rows(0).Item("TnABackDateAcceptance") & ", " & _
                        " SamplingPaddingDays = " & dtHdr.Rows(0).Item("SamplingPaddingDays") & ", " & _
                        " SamplingPriceValidity = " & dtHdr.Rows(0).Item("SamplingPriceValidity") & ", " & _
                        " SamplingTnADays = " & dtHdr.Rows(0).Item("SamplingTnADays") & ", " & _
                        " DefaultSettingUserID = " & IIf(Trim(dtHdr.Rows(0).Item("DefaultSettingUserID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("DefaultSettingUserID")) & "'") & ", " & _
                        " CompanyLetterHead = '" & Trim(dtHdr.Rows(0).Item("CompanyLetterHead")) & "', " & _
                        " UnitID = " & IIf(Trim(dtHdr.Rows(0).Item("UnitID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("UnitID")) & "'") & ", " & _
                        " TestReportID = " & IIf(Trim(dtHdr.Rows(0).Item("TestReportID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("TestReportID")) & "'") & ", " & _
                        " LCurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("LCurrencyID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("LCurrencyID")) & "'") & ", " & _
                        " FCurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("FCurrencyID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("FCurrencyID")) & "'") & ", " & _
                        " " & _
                        " CriticalAllowed = " & dtHdr.Rows(0).Item("CriticalAllowed") & ", " & _
                        " InspectionLevel = " & IIf(Trim(dtHdr.Rows(0).Item("InspectionLevel")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("InspectionLevel")) & "'") & ", " & _
                        " QLMajor = " & IIf(Trim(dtHdr.Rows(0).Item("QLMajor")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("QLMajor")) & "'") & ", " & _
                        " QLMinor = " & IIf(Trim(dtHdr.Rows(0).Item("QLMinor")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("QLMinor")) & "'") & ", " & _
                        " IntimationExpireDuration = " & Val(dtHdr.Rows(0).Item("IntimationExpireDuration")) & ", " & _
                        " MaxIntimationExpireDuration = " & Val(dtHdr.Rows(0).Item("MaxIntimationExpireDuration")) & ", " & _
                        " " & _
                        " POActSYR10 = " & IIf(Trim(dtHdr.Rows(0).Item("POActSYR10")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("POActSYR10")) & "'") & ", " & _
                        " POActSYS01 = " & IIf(Trim(dtHdr.Rows(0).Item("POActSYS01")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("POActSYS01")) & "'") & ", " & _
                        " POActSYS02 = " & IIf(Trim(dtHdr.Rows(0).Item("POActSYS02")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("POActSYS02")) & "'") & ", " & _
                        " DelayDaysCriteria = " & IIf(Trim(dtHdr.Rows(0).Item("DelayDaysCriteria")) = "", "null", "'" & Replace(Trim(dtHdr.Rows(0).Item("DelayDaysCriteria")), "'", "''") & "'") & ", " & _
                        " " & _
                        " Container20FT = " & IIf(dtHdr.Rows(0).Item("Container20FT") = "", "Null", "'" & dtHdr.Rows(0).Item("Container20FT") & "'") & ", " & _
                        " Container40FT = " & IIf(dtHdr.Rows(0).Item("Container40FT") = "", "Null", "'" & dtHdr.Rows(0).Item("Container40FT") & "'") & ", " & _
                        " Container40HQ = " & IIf(dtHdr.Rows(0).Item("Container40HQ") = "", "Null", "'" & dtHdr.Rows(0).Item("Container40HQ") & "'") & ", " & _
                        " Container45FT = " & IIf(dtHdr.Rows(0).Item("Container45FT") = "", "Null", "'" & dtHdr.Rows(0).Item("Container45FT") & "'") & ", " & _
                        " " & _
                        " CustomerPrefix = " & IIf(dtHdr.Rows(0).Item("CustomerPrefix") = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerPrefix") & "'") & ", " & _
                        " VendorPrefix = " & IIf(dtHdr.Rows(0).Item("VendorPrefix") = "", "Null", "'" & dtHdr.Rows(0).Item("VendorPrefix") & "'") & ", " & _
                        "" & _
                        " VRating_OnTimeShip = " & Val(dtHdr.Rows(0).Item("Rating_OnTimeShip")) & ", " & _
                        " VRating_Claim = " & Val(dtHdr.Rows(0).Item("Rating_Claim")) & ", " & _
                        " VRating_Quality = " & Val(dtHdr.Rows(0).Item("Rating_Quality")) & ", " & _
                        " VRating_Social = " & Val(dtHdr.Rows(0).Item("Rating_Social")) & ", " & _
                        " VRating_Environment = " & Val(dtHdr.Rows(0).Item("Rating_Environment")) & ", " & _
                        "" & _
                        " ServicePath = " & IIf(dtHdr.Rows(0).Item("ServicePath") = "", "Null", "'" & dtHdr.Rows(0).Item("ServicePath") & "'") & ", " & _
                        " "

                Case 2              ' 02 - Email Setup
                    strFieldList &= " EmailSuffix = '" & Replace(dtHdr.Rows(0).Item("EmailSuffix"), "'", "''") & "', " & _
                        " SMTPHost = '" & Replace(dtHdr.Rows(0).Item("SMTPHost"), "'", "''") & "', " & _
                        " SMTPPort = " & dtHdr.Rows(0).Item("SMTPPort") & ", " & _
                        " POP3Host = '" & Replace(dtHdr.Rows(0).Item("POP3Host"), "'", "''") & "', " & _
                        " POP3Port = " & dtHdr.Rows(0).Item("POP3Port") & ", " & _
                        " SMTPUser = '" & Replace(dtHdr.Rows(0).Item("SMTPUser"), "'", "''") & "', " & _
                        " SMTPPwd = '" & Replace(dtHdr.Rows(0).Item("SMTPPwd"), "'", "''") & "', " & _
                        " EnableSSL = " & dtHdr.Rows(0).Item("EnableSSL") & ", " & _
                        " Copy2Self = " & dtHdr.Rows(0).Item("Copy2Self") & ", "

                Case 3              ' 03 - Weekly-off
                    strFieldList &= " WeeklyOff = '" & dtHdr.Rows(0).Item("WeeklyOff") & "', "

                Case 9              ' 09 - Password Policy
                    strFieldList &= " PwdExpiryDays = " & dtHdr.Rows(0).Item("PwdExpiryDays") & ", " & _
                        " GraceLogin = " & dtHdr.Rows(0).Item("GraceLogin") & ", " & _
                        " PwdType1 = " & dtHdr.Rows(0).Item("PwdType1") & ", " & _
                        " PwdType2 = " & dtHdr.Rows(0).Item("PwdType2") & ", " & _
                        " PwdType3 = " & dtHdr.Rows(0).Item("PwdType3") & ", " & _
                        " PwdType4 = " & dtHdr.Rows(0).Item("PwdType4") & ", "
                Case 10             ' 10 - User Preferences
                    strFieldList &= " AlertLevel = " & dtHdr.Rows(0).Item("AlertLevel") & ", " & _
                        " ReportSelection = " & dtHdr.Rows(0).Item("ReportSelection") & ", " & _
                        " DashboardOptionID = " & IIf(Trim(dtHdr.Rows(0).Item("DashboardOptionID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("DashboardOptionID")) & "'") & ", " & _
                        " PageSize = " & dtHdr.Rows(0).Item("PageSize") & ", " & _
                        " DateFormat = " & dtHdr.Rows(0).Item("DateFormat") & ", " & _
                        " ShowToolTip = " & dtHdr.Rows(0).Item("ShowToolTip") & ", " & _
                        " GroupEmailAddress = '" & Replace(dtHdr.Rows(0).Item("GroupEmailAddress"), "'", "''") & "', " & _
                        " BaseLanguage = " & IIf(Trim(dtHdr.Rows(0).Item("BaseLanguage")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("BaseLanguage")) & "'") & ", " & _
                        " SecondLanguage = " & IIf(Trim(dtHdr.Rows(0).Item("SecondLanguage")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("SecondLanguage")) & "'") & ", " & _
                        " TnAMinDays = " & Val(dtHdr.Rows(0).Item("TnAMinDays")) & ", " & _
                        " TnAMaxDays = " & Val(dtHdr.Rows(0).Item("TnAMaxDays")) & ", "

                Case 20             ' 20 - Home Page Content
                    strFieldList &= " CompanyDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("CompanyDescr")), "'", "''") & "', " & _
                        " CompanyDescrText = '" & Replace(Trim(dtHdr.Rows(0).Item("CompanyDescrText")), "'", "''") & "', "
            End Select
            ' ------------------------------------------------------------
            ' ===========================================================================================================

            ' == Save Header Information ================================================================================
            If Trim(strFieldList) <> "" Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then ErrorCode2Msg("DB connectivity failed!") : Exit Sub

                strQry = " Update CompanyMaster set " & strFieldList & " " & _
                    " recDirty=1, recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                    " Where prowID = '" & strCompanyID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update the header record!")
                    Exit Sub
                End If
                CommonFxn.ExecuteQuery("Commit Tran")
            End If
            ' ===========================================================================================================

            CommonFxn.Company.SetCompanyDetails()
            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
        Private Sub GetFormValuesToDataTables()
            Dim strValue As String
            ' -- Get Header Information ----------------------------------
            Select Case Val(strConfigID)
                Case 1              ' 01 - Default Values
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaddingDays", Val(Request("txtPaddingDays")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ExtensionPage", Val(Request("txtExtensionPage")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CommissionProjDays", Val(Request("txtCommDays")), blnHdrDirty)

                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SamplingPaddingDays", Val(Request("txtSamplingPaddingDays")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TnABackDateAcceptance", IIf(Request("txtBeforeDayAcceptance") = "", "-1", Val(Request("txtBeforeDayAcceptance"))), blnHdrDirty, "C")
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SamplingTnADays", Val(Request("txtSamplingTnADays")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SamplingPriceValidity", Val(Request("txtSamplingPriceValidity")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "UnitID", Trim(Request("hdUnitID")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TestReportID", Trim(Request("hdTestReportID")), blnHdrDirty)

                    strValue = Format(Val(Request("hdCompanyLetterHead0")), "0") & Format(Val(Request("hdCompanyLetterHead1")), "0") & Format(Val(Request("hdCompanyLetterHead2")), "0")
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyLetterHead", strValue, blnHdrDirty)

                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DefaultSettingUserID", Trim(Request("hdDefaultSettingUserID")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LCurrencyID", Trim(Request("hdLCurrencyID")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FCurrencyID", Trim(Request("hdFCurrencyID")), blnHdrDirty)

                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CriticalAllowed", Val(Request("txtCriticalAllowed")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectionLevel", Trim(Request("hdInspectionLevel")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QLMajor", Trim(Request("hdQLMajor")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QLMinor", Trim(Request("hdQLMinor")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IntimationExpireDuration", Val(Request("txtIntimationExpireDuration")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MaxIntimationExpireDuration", Val(Request("txtMaxIntimationExpireDuration")), blnHdrDirty)

                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POActSYR10", Trim(Request("hdPOActSYR10")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POActSYS01", Trim(Request("hdPOActSYS01")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POActSYS02", Trim(Request("hdPOActSYS02")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DelayDaysCriteria", Trim(Request("hdSaveDelayDaysCriteria")), blnHdrDirty)

                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Container20FT", Trim(Request("hdContainerID20FT")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Container40FT", Trim(Request("hdContainerID40FT")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Container40HQ", Trim(Request("hdContainerID40HQ")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Container45FT", Trim(Request("hdContainerID45FT")), blnHdrDirty)

                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerPrefix", Trim(Request("txtCustomerPrefix")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorPrefix", Trim(Request("txtVendorPrefix")), blnHdrDirty)

                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Rating_OnTimeShip", Trim(Request("txtVRW_OnTimeShip")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Rating_Claim", Trim(Request("txtVRW_Claim")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Rating_Quality", Trim(Request("txtVRW_Quality")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Rating_Social", Trim(Request("txtVRW_Social")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Rating_Environment", Trim(Request("txtVRW_Environment")), blnHdrDirty)

                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ServicePath", Trim(Request("txtServicePath")), blnHdrDirty)

                Case 2              ' 02 - Email Setup
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "EmailSuffix", Trim(Request("txtEmailSuffix")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SMTPHost", Trim(Request("txtSMTPHost")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SMTPPort", Val(Request("txtSMTPPort")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SMTPUser", Trim(Request("txtSMTPUser")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SMTPPwd", Trim(Request("txtSMTPPwd")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "EnableSSL", Val(Request("chkEnableSSL")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Copy2Self", Val(Request("chkCopy2Self")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POP3Host", Trim(Request("txtPOP3Host")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POP3Port", Val(Request("txtPOP3Port")), blnHdrDirty)

                Case 3              ' 03 - Weekly-off
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WeeklyOff", Trim(Request("hdSaveDtl")), blnHdrDirty)

                Case 7              ' 07 - Home Page
                    'blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyDescr", Trim(Request("txtCompanyDescrHTML")), blnHdrDirty)
                    'blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyDescrText", Trim(Request("txtCompanyDescrText")), blnHdrDirty)

                Case 9              ' 09 - Password Policy
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PwdExpiryDays", Val(Request("txtPwdExpiryDays")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "GraceLogin", Val(Request("txtGraceLogin")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PwdType1", Val(Request("CheChar")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PwdType2", Val(Request("CheNum")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PwdType3", Val(Request("UpperLowerLater")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PwdType4", Val(Request("SpecialCharacters")), blnHdrDirty)

                Case 10             ' 10 - User Preferences
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PageSize", Val(Request("txtPageSize")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DateFormat", Val(Request("hdDateFormat")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShowToolTip", Val(Request("hdShowToolTip")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AlertLevel", Val(Request("hdAlertLevel")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReportSelection", Val(Request("hdReportSelection")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DashboardOptionID", Trim(Request("cboDashboardOptionID")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "GroupEmailAddress", Trim(Request("txtGroupEmailAddress")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BaseLanguage", Trim(Request("cboBaseLanguage")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SecondLanguage", Trim(Request("cboSecondLanguage")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TnAMinDays", Trim(Request("txtTnAMinDays")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TnAMaxDays", Trim(Request("txtTnAMaxDays")), blnHdrDirty)

                Case 20             ' 20 - Home Page Content
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyDescr", Trim(Request("txtCompanyDescrHTML")), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyDescrText", Trim(Request("txtCompanyDescrText")), blnHdrDirty)

            End Select
            ' --------------------------------------------------------------------
        End Sub
#End Region

#Region " Delete Data "
        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick

            ' -- Reset Home Page Navigation -----------------------------
            If Val(strConfigID) = 17 Then
                If Not Delete17HomePageNavigation() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------
            ' -- Reset Team Structure ------------------------------------
            If Val(strConfigID) = 35 Then
                If Not Delete35RolesNResponsibilities() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------
            ' -- Reset Code Configuraton ---------------------------------
            If Val(strConfigID) = 77 Then
                If Not Delete77CodeConfiguration() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------
            ' -- Reset Caption Configuraton ------------------------------
            If Val(strConfigID) = 78 Then
                If Not Delete78CaptionConfiguration() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------
            ' -- Reset Rules & Policies ----------------------------------
            If Val(strConfigID) = 79 Then
                If Not Delete79RulesNPolicies() Then Exit Sub
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
                Exit Sub
            End If
            ' ------------------------------------------------------------
            ' ===========================================================================================================

        End Sub
#End Region

#Region "Client Side Code"

        Public Function BuildClientSideScript_DelayColorCode() As String
            Dim intLoop As Integer
            Dim strSomeScript, strValue, arrRow(), arrCol(), strDays, strColorHashCode, strRemoveFlag As String
            strSomeScript = "" : strDays = "" : strColorHashCode = "" : strRemoveFlag = ""

            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            strSomeScript &= "DelayColorCode_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            strValue = Trim(dtHdr.Rows(0).Item("DelayDaysCriteria"))
            arrRow = Split(strValue, "|")

            For intLoop = 0 To arrRow.Length - 1
                arrCol = Split(arrRow(intLoop), "~")

                strValue = ""
                If arrCol.Length > 1 Then strValue = Trim(arrCol(1))
                If Trim(strValue) = "" Then strValue = "white"

                '' --- Initiate Parameters --------------------------------------------------------------------
                strDays = Format(Val(arrCol(0)), "0") : strColorHashCode = Replace(Trim(strValue), "'", "&#39;") : strRemoveFlag = ""
                '' --------------------------------------------------------------------------------------------

                strSomeScript &= "DelayColorCode_addItem('" & strDays & "', '" & strColorHashCode & "', '" & strRemoveFlag & "'); " & vbNewLine

            Next
            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "DelayColorCode_SetIndex(DelayColorCode_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SystemConfigEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('SYSTEMCONFIGENTRY', SystemConfigEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append("_gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Delay Color Code ------------------------------------------------

            Page.ClientScript.RegisterClientScriptInclude("DelayColorCodeJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/DelayColorCode.js")
            sbScript.Append(BuildClientSideScript_DelayColorCode())

            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
