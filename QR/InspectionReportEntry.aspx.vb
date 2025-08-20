Namespace BuyerEaseBH
    Partial Class InspectionReportEntry
        Inherits System.Web.UI.Page


        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public QRParamFxn As QRQualiltyParameter
        Public QRProductinStatusFxn As QRProductionStatus
        Public DicCapFxn As DictionaryCaption

        Public dtHdr, dtItemHdr, dtQRComment, dtSize, dtShipTo, dtShipToSize, dtShipToList, dtFormConfig, dtDigitals As DataTable

        Public strOptionID, scScript, sVal, strpRowID, strQry, strAuditLog, strQRStatus, strBtnCaption, strPOTypeID, strPOItemNO, arrConfig(), strValue, strValue2 As String
        Public intDtFormat, intMode, intInspectionMode, intCloseMe, intLoop, intOpenWindow, iRule_POTnATargetDate, int2InspectCartons, intAQLFormula, intPOTestReportMode, intVendorAcceptance, iIntimationExpireDuration, intMoreParamFormat As Integer
        Public intInspFabricColumn As Integer = 2
        Public ActivityID As String = ""
        Public blnRefresh, blnCanAccept, blnApplicablility, blnApprovalDate As Boolean
        Public blnShowAllPorts, blnShowSizeQty, blnShowShipToQty, blnShowCartons, blnWorkmanship, IsPOApprovalEnabled, _
               blnOverAllInspection, blnPackagingAppearance, blnPackagingMeasurement, blnBarcodes, blnOnSiteTest, blnSamplePurpose, blnItemMeasurement, blnDigital, _
               AvailableCartonManualFeeding, blnModifyInspectionDt, blnEnclosure, blnHologram As Boolean
        Public blnFabicInspection As Boolean = False '=================BY VIJAY ==============================
        'blnModifyInspectionDt Add By  DK 21July15
#Region " Web Form Designer Generated Code "
        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region


        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(InspectionReportEntry))
            blnShowAllPorts = True
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)
            POFxn = New POClass(CommonFxn)
            QRParamFxn = New QRQualiltyParameter(CommonFxn)
            QRProductinStatusFxn = New QRProductionStatus(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intOpenWindow = Val(Request("OpenAdd"))

            If Trim(Request("hdRowID")) <> "" Then strpRowID = Trim(Request("hdRowID"))
            If Val(Request("hdOpenWindow")) > 0 Then intOpenWindow = Val(Request("hdOpenWindow"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
                Exit Sub
            End If

            If Trim(strpRowID) = "" Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/QR/QRPOItemListHelp.aspx?OptionID=" & strOptionID)
                Exit Sub
            End If

            If Not Page.IsPostBack Then
                If Val(FrontObject.RetrieveInfo("QRFeedbackhdr", "pRowID = '" & Trim(strpRowID) & "'", "ISNULL(InspectionVersion,0)")) < 1 Then
                    intLoop = Val(FrontObject.RetrieveInfo("QRFeedbackhdr", "pRowID = '" & Trim(strpRowID) & "'", "ISNULL(InspectionMode,0)"))
                    strQry = IIf(intLoop = 1, "InspectionEntryX.aspx", IIf(intLoop < 1, "InspectionEntry.aspx", ""))
                    If Trim(strQry) <> "" Then Response.Redirect(Request.RawUrl.Replace("InspectionReportEntry.aspx", strQry))
                End If
            End If

            scScript = ""
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            iRule_POTnATargetDate = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~53"))
            blnApprovalDate = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~89")) > 0

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()
            DicCapFxn.LoadDictionaryCaption("51")

            ' ----- Set Attributes ---------------------------------------------
            cboInspectionLvl.Attributes.Add("onChange", "GetSampleSizeQty(1)")
            cboQLMajor.Attributes.Add("onChange", "GetSampleSizeQty(1)")
            cboQLMinor.Attributes.Add("onChange", "GetSampleSizeQty(1)")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~646") & " " & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & "')")
            ' ------------------------------------------------------------------

            ' ----- Audit Log --------------------------------------------------
            strAuditLog = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~561") & " " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~597") & "]"
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strAuditLog &= "," & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~562") & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~589") & " " & Trim(dtHdr.Rows(0).Item("recUserName"))

            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~561") & " " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~597") & "]"
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strValue &= "," & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~562") & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strValue &= " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~589") & " " & Trim(dtHdr.Rows(0).Item("recUserName"))

            strAuditLog &= IIf(Trim(strAuditLog) <> Trim(strValue), " " & strValue, "")
            ' ------------------------------------------------------------------
            '----------------------------BY VIJAY----------------------------
            Dim c2 As Integer = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~03")) > 0
            If Val(c2) = 0 Then
                blnFabicInspection = True
            Else
                blnFabicInspection = False
            End If

            blnApplicablility = IIf(blnFabicInspection And ActivityID = "SYS0000011", True, False)
            '----------------------------BY VIJAY----------------------------
            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~544") & " - " & FrontObject.removeZeros(Trim(strpRowID), 3)
            strValue2 = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~544") & " - " & FrontObject.removeZeros(Trim(strpRowID), 3)

            Me.Title = strValue & IIf(strValue <> strValue2, " " & strValue2, "")
            'Me.Title = "Inspection Report (No. " & FrontObject.removeZeros(Trim(strpRowID), 3) & ""
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("INSPECTIONENTRY")
            BuildDocMenu()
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

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim iVal As Integer = 0
            ' ======== Load Query ==========================================================================
            ' -------- Load Header ---------------------------------------------
            strQry = " SELECT QRHdr.pRowID, QRHdr.POType, QRHdr.DefectListType, QRHdr.InspectionDt, QRHdr.RecApproveDt, QRHdr.RecApproveUser, " & _
                " QRHdr.AQLFormula, QRHdr.AutoFillQty, QRHdr.AutoFillAcceptedQty, QRHdr.AutoFillCarton, ISNULL(QRHdr.QRParamFormat,0) As QRParamFormat, " & _
                " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " CustomerAbbrv = (CASE WHEN ISNULL(Cust.Abbrv,'') <> '' Then ISNULL(Cust.Abbrv,'') ELSE ISNULL(Cust.DisplayName,'') END), " & _
                " ISNULL(QRHdr.CompanyID,'') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " VendorAbbrv = (CASE WHEN ISNULL(Ven.Abbrv,'') <> '' Then ISNULL(Ven.Abbrv,'') ELSE ISNULL(Ven.DisplayName,'') END), " & _
                " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(VenAdd.DisplayName, '') as VendorAddress, QRHdr.VendorContact, " & _
                " ISNULL(QRHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR, ISNULL(shQR.Email,'') As QREmail, " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector, ISNULL(sdQR.Email,'') As InspectorEmail, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " ActivityAbbrv = (CASE WHEN ISNULL(gActivity.Abbrv,'') <> '' Then ISNULL(gActivity.Abbrv,'') ELSE ISNULL(gActivity.MainDescr,'') END), " & _
                " ISNULL(QRHdr.SampleCodeID, '') as SampleCodeID, ISNULL(SampleSize.MainDescr,'') as SampleSizeDescr, " & _
                " ISNULL(QRHdr.InspectionLevel, '') as InspectionLevelID, " & _
                " ISNULL(QRHdr.QLMajor,'') as QLMajorID, ISNULL(QRHdr.QLMinor, '') as QLMinorID, " & _
                " QRHdr.AvailableQty, QRHdr.AllowedInspectionQty, QRHdr.InspectedQty, QRHdr.AcceptedQty, QRHdr.ShortStockQty, " & _
                " QRHdr.CartonsPacked, QRHdr.AllowedCartonInspection, QRHdr.CartonsInspected, " & _
                " QRHdr.CritialDefectsAllowed, QRHdr.MajorDefectsAllowed, QRHdr.MinorDefectsAllowed, " & _
                " QRHdr.CriticalDefect, QRHdr.MajorDefect, QRHdr.MinorDefect, " & _
                " ISNULL(QRHdr.Status, '') as Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                " ISNULL(QRHdr.ArrivalTime, '') as ArrivalTime, ISNULL(QRHdr.InspStartTime,'') As InspStartTime, " & _
                " ISNULL(QRHdr.CompleteTime,'') As CompleteTime, "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " (Case ISNULL(QRHdr.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                'strQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
                strQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '0' Else '0' End) As TeamMode, "
            Else
                strQry &= " [dbo].[GetQRTeamModeX] (QRHdr.QRID,QRHdr.pRowID,'" & CommonFxn.User.ID & "') As TeamMode, "
            End If

            strQry &= " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRHdr.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRHdr.recDt) recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName, " & _
                " ISNULL(QRHdr.POQAStatusID,'') as POQAStatusID, ISNULL(gdPOQAStatus.MainDescr,'') as POQAStatusDs, 0 as POStatusDirty, " & _
                " ISNULL(QRHdr.POQAStatusChangeID,'') as POQAStatusChangeID, ISNULL(gdPOQAChange.MainDescr,'') as POQAStatusChangeDs, QRHdr.POQAStatusChangeDescr, " & _
                " POQAStatusReason = (Case When QRHdr.POQAStatusChangeID is null Then QRHdr.POQAStatusChangeDescr Else ISNULL(gdPOQAChange.MainDescr,'') End), " & _
                " " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '71' And e1.ContextID = QRHdr.pRowID) As EnclCount, " & _
                " Count=(Select Count(*) From POQAStatusHistory where POQAStatusHistory.InspectionID = QRHdr.pRowID and POQAStatusHistory.Type='21'), " & _
                " ISNULL(QRHdr.TypeofInspection, '') as TypeofInspection, ISNULL(QRHdr.InspectionPlan, '') as InspectionPlan, ISNULL(QRHdr.SamplingPlan, '') as SamplingPlan, " & _
                " CONVERT(VARCHAR(100),'') As PONo, CONVERT(VARCHAR(MAX),'') As BuyerPONo, CONVERT(VARCHAR(10),'') As POID, CONVERT(int,0) As POStatus, " & _
                " " & _
                " QRHdr.VendorAcceptanceIntimation, ISNULL(VendorAcceptancePrintFormate,0) As VendorAcceptancePrintFormate, " & _
                " VendorAcceptanceIntimationHours = ISNULL(DATEDIFF(hh,QRHdr.VendorAcceptanceIntimation, (CASE WHEN QRHdr.VendorAcceptanceOn is null THEN getdate() ELSE QRHdr.VendorAcceptanceOn END)),0), " & _
                " QRHdr.VendorAcceptanceOn, ISNULL(QRHdr.VendorAcceptanceComment,'') As VendorAcceptanceComment, " & _
                " ISNULL(QRHdr.VendorAcceptanceHostAddress,'') As VendorAcceptanceHostAddress, " & _
                " ISNULL(VAum.UserName,'') As VendorAppectanceByUser, ISNULL(VendorAppectanceByName,'') As VendorAppectanceByName, " & _
                " ISNULL(VendorAppectanceByEmail,'') as VendorAppectanceByEmail ," & _
                " " & _
                " ISNULL(QRHdr.InspectionMode,0) As InspectionMode, QRHdr.ProductionCompletionDt, ISNULL(QRHdr.ProductionStatusRemark,'') As ProductionStatusRemark " & _
                " FROM QRFeedbackhdr QRHdr " & _
                " LEFT JOIN AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " LEFT JOIN AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                " LEFT JOIN AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " LEFT JOIN AssoAddress VenAdd On VenAdd.pRowID = QRHdr.VendorAddress And VenAdd.AssoMainID = '02' " & _
                " LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " LEFT JOIN GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId  " & _
                " LEFT JOIN GenMst SampleSize On SampleSize.pGenRowID = QRHdr.SampleCodeID  " & _
                " LEFT JOIN GenMst gdPOQAStatus On gdPOQAStatus.pGenRowID = QRHdr.POQAStatusID " & _
                " LEFT JOIN GenMst gdPOQAChange On gdPOQAChange.pGenRowID = QRHdr.POQAStatusChangeID " & _
                " LEFT JOIN sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " LEFT JOIN UserMaster um On um.pUserID = QRHdr.recUser " & _
                " LEFT JOIN UserMaster Addum On Addum.pUserID = QRHdr.recAddUser " & _
                " LEFT JOIN UserMaster VAum On VAum.pUserID = QRHdr.VendorAppectanceByID " & _
                " Where QRHdr.pRowID = '" & Trim(strpRowID) & "'"
            If CommonFxn.User.ContactType > 0 Then
                strQry &= " And " & IIf(CommonFxn.User.ContactType = 2, "QRHdr.VendorID", "QRHdr.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then
                    strQry &= " And QRHdr.pRowID in (Select QRPOItemDtl.QRHdrID From QRPOItemDtl " & _
                        "               INNER JOIN POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
                        "               INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "               INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                        "               Where QRPOItemDtl.QRHdrID = QRHdr.pRowID " & _
                        "                   And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                        "                               = '" & Trim(CommonFxn.User.AssoContactID) & "' ) "
                End If
            End If
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            ActivityID = DataSet.Tables(0).Rows(0)("ActivityID").ToString()
            ' ==============================================================================================

            ' ----- Audit Log --------------------------------------------------
            'strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            'If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
            '    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            'End If
            'strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            ' ------------------------------------------------------------------

            ' ---- Set Mode ----------------------------------------------------
            If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
            If InStr("__20__40__45__50__60__62__65__", "_" & Trim(dtHdr.Rows(0).Item("Status")) & "_") > 0 _
                    OrElse Val(dtHdr.Rows(0).Item("TeamMode")) > 0 Then       ' Accepted, Rejected
                intMode = 0
            Else : intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If
            '-------------------------------------------------------------------

            ' ---- Set Variables -----------------------------------------------
            strpRowID = Trim(dtHdr.Rows(0).Item("pRowID"))
            strPOTypeID = dtHdr.Rows(0).Item("POType")
            strQRStatus = Trim(dtHdr.Rows(0).Item("Status"))
            intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))
            intMoreParamFormat = Val(dtHdr.Rows(0).Item("QRParamFormat"))
            intAQLFormula = Val(dtHdr.Rows(0).Item("AQLFormula")) : blnOverAllInspection = True '' intAQLFormula > 1

            '' 0~Square root of To-Inspect-Qty|1~Square Root of Available-Cartons|3~Double of Square Root of Available-Cartons|2~(To-Inspect Qty) * (Cartons Packed) / (Available QTY)|9~Hide
            int2InspectCartons = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.NoOfToInspectCartonCalculation, Trim(dtHdr.Rows(0).Item("ActivityID")))

            ' 0~Not Required|2~Intimation Only|6~Acceptance Required, Intimate with link only|7~Acceptance Required, Intimate with report only|9~Acceptance Required, Intimate with link and report
            intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, Trim(dtHdr.Rows(0).Item("ActivityID")))

            ' 0~Not Applicable|1~Applicable
            blnShowSizeQty = (intInspectionMode < 4) : blnShowShipToQty = blnShowSizeQty
            If blnShowSizeQty AndAlso FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))) <> FrontCommon.InspectionActivityGroup.Final Then
                blnShowSizeQty = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SizeWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
                blnShowShipToQty = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PortWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
            End If

            ' 0~Show|7~Hide
            blnPackagingAppearance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingAppearance, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnPackagingMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show|7~Hide
            blnShowCartons = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.CartonPackDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 5

            '' 0~Show|7~Hide
            blnBarcodes = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.BarcodeDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|2~Show, Do not print|7~Hide
            blnWorkmanship = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.WorkmanshipAndDefectChecklist, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 5

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnOnSiteTest = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.OnSiteTestsDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnSamplePurpose = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SampleCollectedDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnItemMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ItemMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show Test Activities As Required|3~Show Test Reports as Available|1~Show, but do not print|7~Hide
            intPOTestReportMode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.TestReportsAsPerTnA, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnDigital = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.DigitalsPhotosImages, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            ' ------------------------------------------------------------------

            blnEnclosure = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~99")) = 0
            blnHologram = CommonFxn.GetOption("301061031")

            ' ======== Load Details ========================================================================
            ' -- Load PO Item Details ------------------------------------------
            LoadItemDetails()
            ' ------------------------------------------------------------------

            ' ---- Load Quality Parameters -------------------------------------
            QRParamFxn.LoadQRParamDetails(intMode, Trim(dtHdr.Rows(0).Item("pRowID")), , FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))))
            ' ------------------------------------------------------------------

            ' ---- Load Productin Status -------------------------------------
            QRProductinStatusFxn.LoadQRProductionStatusDetails(intMode, Trim(dtHdr.Rows(0).Item("pRowID")), FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))))
            ' ------------------------------------------------------------------
            ' ==============================================================================================

            ' ----- Load & Set Combo -------------------------------------------
            If Not IsPostBack Then
                FrontObject.FillAssociateAddress(cboVendorAddress, "02", dtHdr.Rows(0).Item("VendorID"), "AddrType < 30", "[" & CommonFxn.SystemValues.Item("CompanyName") & "]")
                FrontObject.FillEnableSubTeamMembers(cboInspectorId, Trim(dtHdr.Rows(0).Item("QRID")), , , Trim(dtHdr.Rows(0).Item("InspectorID")))

                FrontObject.FillSysData(cboStatus, "36")
                FrontObject.FillGenDef(cboPOQAStatus, "360", "", "", "[not selected]", "pGenRowID")

                FrontObject.FillInspectionLevel(cboInspectionLvl)
                FrontObject.FillInspectionLevel(cboQLMajor, "QL")
                FrontObject.FillInspectionLevel(cboQLMinor, "QL")
                FrontObject.FillGenDef(cboTypeInspection, "505", "", "", "", "pGenRowID")
                FrontObject.FillGenDef(cboInspectionPlan, "510", "", "", "[Not Selected]", "pGenRowID")
                FrontObject.FillGenDef(cboSamplePlan, "515", "", "", "[Not Selected]", "pGenRowID")

                FrontObject.FindDropDown(cboVendorAddress, dtHdr.Rows(0).Item("VendorAddressID"))
                FrontObject.FindDropDown(cboInspectorId, dtHdr.Rows(0).Item("InspectorID"))

                FrontObject.FindDropDown(cboStatus, dtHdr.Rows(0).Item("Status"))
                FrontObject.FindDropDown(cboPOQAStatus, dtHdr.Rows(0).Item("POQAStatusID"))

                FrontObject.FindDropDown(cboInspectionLvl, dtHdr.Rows(0).Item("InspectionLevelId"))
                FrontObject.FindDropDown(cboQLMajor, dtHdr.Rows(0).Item("QLMajorId"))
                FrontObject.FindDropDown(cboQLMinor, dtHdr.Rows(0).Item("QLMinorId"))
                FrontObject.FindDropDown(cboTypeInspection, dtHdr.Rows(0).Item("TypeofInspection"))
                FrontObject.FindDropDown(cboInspectionPlan, dtHdr.Rows(0).Item("InspectionPlan"))
                FrontObject.FindDropDown(cboSamplePlan, dtHdr.Rows(0).Item("SamplingPlan"))
            End If
            ' ------------------------------------------------------------------

            cboInspectionLvl.Enabled = intMode > 0 AndAlso cboInspectionLvl.Items.Count > 1
            cboQLMajor.Enabled = intMode > 0 AndAlso cboQLMajor.Items.Count > 1
            cboQLMinor.Enabled = intMode > 0 AndAlso cboQLMinor.Items.Count > 1

            cboTypeInspection.Enabled = intMode > 0 AndAlso cboTypeInspection.Items.Count > 1
            cboInspectionPlan.Enabled = intMode > 0 AndAlso cboInspectionPlan.Items.Count > 1
            cboSamplePlan.Enabled = intMode > 0 AndAlso cboSamplePlan.Items.Count > 1

            cboStatus.Visible = intMode > 0 AndAlso cboStatus.Items.Count > 1
            cboPOQAStatus.Visible = intMode > 0 AndAlso cboPOQAStatus.Items.Count > 1
            cboVendorAddress.Enabled = intMode > 0 AndAlso cboVendorAddress.Items.Count > 1
            cboInspectorId.Enabled = intMode > 0 AndAlso cboInspectorId.Items.Count > 1

            btnRework.Visible = InStr("__20__40__45__50__60__62__65__", "_" & Trim(dtHdr.Rows(0).Item("Status")) & "_") > 0 _
                    AndAlso Val(dtHdr.Rows(0).Item("TeamMode")) = 0 _
                    AndAlso CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") _
                    AndAlso IsDBNull(dtHdr.Rows(0).Item("recApproveDt"))
            btnDelete.Visible = InStr("__20__40__45__50__60__62__65__", "_" & Trim(dtHdr.Rows(0).Item("Status")) & "_") < 1 _
                    AndAlso Val(dtHdr.Rows(0).Item("TeamMode")) = 0 _
                    AndAlso CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            btnQAApproval.Visible = InStr("__40__45__50__60__62__65__", "_" & Trim(dtHdr.Rows(0).Item("Status")) & "_") > 0 _
                    AndAlso CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "022")
            btnQAApproval.Value = IIf(Not IsDBNull(dtHdr.Rows(0).Item("recApproveDt")), "Dis Approve", "Approve")
            'And Val(dtHdr.Rows(0).Item("TeamMode")) = 0 _

            'Modify Inspection Dt For Krimson 21JulyDK
            blnModifyInspectionDt = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "033")

            Return True
        End Function

        Private Sub LoadItemDetails()
            Dim strOrderBy, strView As String
            strOrderBy = "" : strView = ""

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~28")) > 0 AndAlso intInspectionMode < 4 Then
                If intInspectionMode < 1 Then strOrderBy &= " (CASE WHEN ISNULL(PO.BuyerPONo,'') <> '' THEN ISNULL(PO.BuyerPONo,'') ELSE ISNULL(PO.IIPONo,'') END), "
                strOrderBy &= "(CASE WHEN PO.POType < 50 AND ISNULL(Hdr.CustomerItemRef,'') <> '' THEN ISNULL(Hdr.CustomerItemRef,'') WHEN PO.POType >= 50 AND ISNULL(Hdr.VendorItemRef,'') <> '' THEN ISNULL(Hdr.VendorItemRef,'') ELSE '' END)+ '' +  ISNULL(DtlItm.ItemNo,'') + '' + ISNULL(GenMst.MainDescr,'') "
            Else
                strOrderBy &= IIf(intInspectionMode > 3, "ISNULL(QRItemHdr.BaseMaterialID,''),", "") & " QRItem.QRPOItemHdrID, QRItem.pRowID "
            End If

            ' -------- Enclosure Count -----------------------------------------
            strView = " ISNULL((Select Sum(t.EnclCount) As EnclCount From ( "
            ' PO Item
            strView &= " SELECT Count(e1.pRowID) As EnclCount " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID " & _
                " INNER JOIN Enclosures e1 on e1.ContextType='11' AND e1.ContextID = ItemMst.pRowID And numVal1 > 0 " & _
                " WHERE QRItem.QRPOItemHdrID = QRItemHdr.pRowID "
            ' PO TnA 
            strView &= "        UNION       " & _
                " SELECT Count(e1.pRowID) As EnclCount " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID    " & _
                " INNER JOIN POTnA on POTnA.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN Enclosures e1 on e1.ContextType='41' AND e1.ContextID = POTnA.pRowID " & _
                " INNER JOIN GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID  " & _
                " WHERE QRItem.QRPOItemHdrID = QRItemHdr.pRowID "
            ' PO Item
            strView &= "        UNION       " & _
                " SELECT Count(e1.pRowID) As EnclCount " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " INNER JOIN Enclosures e1 on e1.ContextType='52' AND e1.ContextID = POItemHdr.pRowID " & _
                " LEFT JOIN sysData22 sys on sys.GenID ='11' and sys.MainID = e1.ContextType And sys.SubID = e1.EnclType " & _
                " WHERE QRItem.QRPOItemHdrID = QRItemHdr.pRowID And sys.SubID <> '05'"
            ' PO Header
            strView &= "        UNION       " & _
                " SELECT Count(e1.pRowID) As EnclCount " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID" & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID    " & _
                " INNER JOIN Enclosures e1 on e1.ContextType='51' AND e1.ContextID = POHdr.pRowID " & _
                " LEFT JOIN sysData22 sys on sys.GenID ='11' and sys.MainID = e1.ContextType And sys.SubID = e1.EnclType " & _
                " WHERE QRItem.QRPOItemHdrID = QRItemHdr.pRowID And sys.SubID <> '05'" & _
                " ) t ),0) "
            ' ------------------------------------------------------------------


            ' ======== Load Item Details ===================================================================
            ' -- Load Inspection Report PO Item Details ------------------------
            strQry = " Select QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrID, QRItem.QRPOItemHdrID, ISNULL(POTnA.pRowID,'') As POTnARowID, /*QRItem.POTnARowID, */ " & _
                " " & _
                " QRItem.AvailableQty, QRItem.AcceptedQty, QRItem.FurtherInspectionReqd, QRItem.ShortStockQty, " & _
                " " & _
                " EnclCount = " & IIf(blnEnclosure, strView, "''") & ", " & _
                " " & _
                " ISNULL(QRItemHdr.SampleCodeID, '') as SampleCodeID, ISNULL(SampleSize.MainDescr,'') as SampleSizeDescr, " & _
                " QRItemHdr.AllowedInspectionQty, QRItemHdr.InspectedQty, " & _
                " QRItem.CartonsPacked2, QRItemHdr.CartonsPacked, QRItemHdr.AllowedCartonInspection, QRItemHdr.CartonsInspected, " & _
                " QRItemHdr.CriticalDefectsAllowed, QRItemHdr.MajorDefectsAllowed, QRItemHdr.MinorDefectsAllowed, " & _
                " QRItemHdr.CriticalDefect, QRItemHdr.MajorDefect, QRItemHdr.MinorDefect, " & _
                " " & _
                " ISNULL(QRItem.BaseMaterialID, '') As QRItemBaseMaterialID, ISNULL(QRItemMM.ItemDescr, '') As QRItemBaseMaterialDs, " & _
                " ISNULL(QRItem.BaseMaterial_AddOnInfo, '') As QRItemBaseMaterial_AddOnInfo, " & _
                " " & _
                " ISNULL(gdResult_PKG_App.MainDescr,'') As PKG_App_InspectionResult, " & _
                " ISNULL(gdResult_PKG_Me.MainDescr,'') As PKG_Me_InspectionResult, " & _
                " ISNULL(gdResult_Barcode.MainDescr,'') As Barcode_InspectionResult, " & _
                " ISNULL(gdResult_OnSiteTest.MainDescr,'') As OnSiteTest_InspectionResult, " & _
                " ISNULL(gdResult_ItemMeasurement.MainDescr,'') As ItemMeasurement_InspectionResult, " & _
                " ISNULL(gdResult_WorkmanShip.MainDescr,'') As WorkmanShip_InspectionResult, " & _
                " ISNULL(gdResult_Overall.MainDescr,'') As Overall_InspectionResult, " & _
                " TestReportStatus = [dbo].[GetQRItemTestReportStatus] (QRItem.QRPOItemHdrID, null), " & _
                " SamplePurpose_Count = (SELECT COUNT(*) FROM QRPOItemDtl_Sample_Purpose qd0 Where qd0.QRPOItemHdrID = QRItem.QRPOItemHdrID), " & _
                " Digital_Count = (SELECT COUNT(*) FROM QRPOItemDtl_Image qd0 Where qd0.QRPOItemHdrID = QRItem.QRPOItemHdrID), " & _
                " " & _
                " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.pRowID,'') As POID, PO.POType, " & _
                " PO.OrderType, ISNULL(genPOLvl.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr, " & _
                " ISNULL(PO.MRTeam,'') As MRTeam, ISNULL(shMR.UserName,'') As MRName, " & _
                " PO.ReciptDate, PO.BuyerPODt, Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As ShipTargetDt, " & _
                " Hdr.ExFactory, Hdr.ExtendedDt, Hdr.HotStatus, ISNULL(gdShipVia.MainDescr, '') As ShipVia, " & _
                " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   Where DlyExtn.POItemHdrID = Hdr.pRowID),0) As NoOfExtension, " & _
                " ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)) As LatestDelDt, " & _
                " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt))) As ETD, POTnA.EstimatedDt, " & _
                " ISNULL(Hdr.pRowID,'') As POHdrRowID, ISNULL(Hdr.ItemID,'') As SetItemID, ISNULL(DtlItm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(Hdr.SizeGroupID,'') as POSizeGroupID, Hdr.IDescr As ProductSize," & _
                " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, " & _
                " ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, ISNULL(Hdr.OPQty, 0) As POMstPackQty, " & _
                " ISNULL(Dtl.pRowID,'') as PODtlRowID, ISNULL(Dtl.ItemID,'') as ItemID, " & _
                " " & IIf(intInspectionMode < 4, "ISNULL(Dtl.OrderQty, 0)", " ISNULL(POTnA.ReqdQty, 0) ") & " As OrderQty, " & _
                " ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(Dtl.ColorID,'') As ColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(Hdr.SizeGroupID, ISNULL(DtlItm.SizeGroupID,'')) As ItemSizeGroupID, ISNULL(gdProduct.numVal3,0) As IsSize, " & _
                " ISNULL(DtlItm.BaseMatID,'') As BaseMatID, ISNULL(mm.ItemDescr,'') As BaseMatDescr, " & _
                " ISNULL((Select Top 1 gdSz.SizeGroupDescr From POItemDtlSizeDtl poSz " & _
                "           INNER JOIN GenSizeGroupMst gdSz on gdSz.pRowID = poSz.ItemSizeID " & _
                "           Where poSz.POItemDtlID = Dtl.pRowID And poSz.SetSizeID is null),'') As SizeDescr, " & _
                " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(DtlItm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(gdProduct.MainDescr,'') As Product, Dtl.EndDt, " & _
                " ISNULL((Select Count(*) From POTnA a Where a.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                "       And a.ActualDt is null And a.EstimatedDt is not null " & _
                "       And DateDiff(dd, a.EstimatedDt, POTnA.EstimatedDt) > 0 " & _
                "       And a.SubTeamID = POTnA.SubTeamID And a.recEnable = 1),0) As TnANotDoneCount, " & _
                " ISNULL((Select Count(*) From QRPOItemDtl AnyQRItem " & _
                "       INNER JOIN QRFeedbackhdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItem.QRHdrID " & _
                "                   And AnyQRHdr.ActivityID = QRHdr.ActivityID " & _
                "       Where AnyQRItem.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                "       And AnyQRItem.QRHdrID <> QRItem.QRHdrID),0) as OtherQualityReportCount, " & _
                " ISNULL((SELECT Sum(Case " & _
                "                 When Convert(int, OthQRHdr.Status) in (0, 10, 30) Then " & IIf(intInspectionMode < 4, "ISNULL(OthQRPO.OrderQty, 0)", "ISNULL(OthPOTnA.ReqdQty, 0)") & " " & _
                "                 When Convert(int, OthQRHdr.Status) in (40, 45, 50) Then OthQRItemDtl.AcceptedQty " & _
                "                 Else OthQRItemDtl.AvailableQty " & _
                "           End) " & _
                " 	    FROM QRPOItemDtl OthQRItemDtl " & _
                " 	    INNER JOIN QRPOItemHdr OthQRItemHdr on OthQRItemHdr.pRowID = OthQRItemDtl.QRPOItemHdrID " & _
                " 	    INNER JOIN QRFeedbackHdr OthQRHdr on OthQRHdr.pRowID = OthQRItemHdr.QRHdrID AND OthQRHdr.ActivityID = QRHdr.ActivityID " & _
                "         	    AND Convert(int, OthQRHdr.Status) in (0, 10, 30, 40, 45, 50) " & _
                "       INNER JOIN POItemDtl OthQRPO on OthQRPO.pRowID = OthQRItemDtl.POItemDtlRowID " & _
                " 	    LEFT JOIN POTnA OthPOTnA ON OthPOTnA.POItemDtlRowID = OthQRItemDtl.POItemDtlRowID " & _
                " 	            AND OthPOTnA.ActivityID = OthQRHdr.ActivityID " & _
                " 	            " & IIf(intInspectionMode > 3, " AND OthPOTnA.MaterialID = OthQRItemHdr.BaseMaterialID ", "") & " " & _
                " 	    WHERE OthQRItemDtl.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                " 	        AND OthQRItemDtl.QRHdrID <> QRItem.QRHdrID" & _
                " 	        " & IIf(intInspectionMode > 3, " AND OthPOTnA.MaterialID = POTnA.MaterialID ", "") & " " & _
                " 	        ),0) As EarlierInspected, " & _
                " ISNULL(QRItem.SampleRqstHdrlRowID, '') As SampleRqstHdrlRowID, ISNULL(SmplRqstHdr.OPQty,0) as MstPackQty, " & _
                " (Select Count(*) From POItemHdrShipToDtl Where POItemHdrShipToDtl.POItemHdrID =  Hdr.pRowID and ISNULL(POItemHdrShipToDtl.ComponentType,0)>1 ) As ShipToCount, " & _
                " 0 As recDirty, 1 As IsSelected, 0 As SizeBreakUP, 0 As ShipToBreakUP, " & _
                " POItemStatus = dbo.fnPOItemStatus(PO.Status, Hdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " PO.Status as POStatus, Hdr.Status as ItemStatus ,IsNull(DtlItm.HologramNo,'') As HologramNo, DtlItm.HoloGram_Expirydt As HoloGram_Expirydt  " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemHdr QRItemHdr On QRItemHdr.pRowID = QRItem.QRPOItemHdrID " & _
                " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
                " INNER JOIN POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.POItemHdrID  " & _
                " INNER JOIN POHdr PO on PO.pRowID = Hdr.POID " & _
                " LEFT JOIN vwMaterialMst QRItemMM On QRItemMM.pRowID = QRItemHdr.BaseMaterialID " & _
                " LEFT JOIN GenMst gdResult_Overall On gdResult_Overall.GenID = '530' AND gdResult_Overall.pGenRowID = QRItemHdr.Overall_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_PKG_App On gdResult_PKG_App.GenID = '530' AND gdResult_PKG_App.pGenRowID = QRItemHdr.PKG_App_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_PKG_Me On gdResult_PKG_Me.GenID = '530' AND gdResult_PKG_Me.pGenRowID = QRItemHdr.PKG_Me_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_Barcode On gdResult_Barcode.GenID = '530' AND gdResult_Barcode.pGenRowID = QRItemHdr.Barcode_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_OnSiteTest On gdResult_OnSiteTest.GenID = '530' AND gdResult_OnSiteTest.pGenRowID = QRItemHdr.OnSiteTest_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_ItemMeasurement On gdResult_ItemMeasurement.GenID = '530' AND gdResult_ItemMeasurement.pGenRowID = QRItemHdr.ItemMeasurement_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_WorkmanShip On gdResult_WorkmanShip.GenID = '530' AND gdResult_WorkmanShip.pGenRowID = QRItemHdr.WorkmanShip_InspectionResultID " & _
                " LEFT JOIN POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                "                               " & IIf(intInspectionMode > 3, "AND ISNULL(QRItemHdr.BaseMaterialID, '') = ISNULL(POTnA.MaterialID,'')", "") & "          " & _
                " LEFT JOIN ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
                " LEFT JOIN vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                " LEFT JOIN gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
                " LEFT JOIN GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                " LEFT JOIN GenMst SampleSize On SampleSize.pGenRowID = QRItemHdr.SampleCodeID  " & _
                " LEFT JOIN GenMst genPOLvl On genPOLvl.pGenRowID = PO.POLevelID " & _
                " LEFT JOIN GenMst GenPrjName On GenPrjName.pGenRowID = PO.ProjectName " & _
                " LEFT JOIN GenMst GenPOCatg On GenPOCatg.pGenRowID = PO.POCatgID " & _
                " LEFT JOIN SampleRqstHdr SmplRqstHdr On SmplRqstHdr.pRowID = QRItem.SampleRqstHdrlRowID " & _
                " LEFT JOIN GenMst gdShipVia On gdShipVia.pGenRowID = Hdr.ShipModeID " & _
                " LEFT JOIN SubTeamHeader shMR ON shMR.pRowID = PO.MRTeam " & _
                " WHERE QRItem.QRHdrID = '" & Trim(strpRowID) & "' "
            If Trim(strOrderBy) <> "" Then strQry &= " ORDER BY " & Trim(strOrderBy)
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtItemHdr = DataSet.Tables(0)
            ' ==============================================================================================

            ' -- Load 1st PO Details -------------------------------------------
            If intInspectionMode = 1 AndAlso dtItemHdr.Rows.Count > 0 Then
                dtHdr.Rows(0).Item("POID") = Trim(dtItemHdr.Rows(0).Item("POID"))
                dtHdr.Rows(0).Item("PONo") = Trim(dtItemHdr.Rows(0).Item("IIPONo"))
                dtHdr.Rows(0).Item("BuyerPONo") = Trim(dtItemHdr.Rows(0).Item("PONO"))
                dtHdr.Rows(0).Item("POStatus") = Val(dtItemHdr.Rows(0).Item("POStatus"))
            End If
            ' ------------------------------------------------------------------

            ' ======== Load Inspection Report Comments =====================================================
            ' -- Build Query ---------------------------------------------------
            strQry = " Select pRowID, Comments, 0 As RemoveFlag " & _
                " From QRFeedbackComments " & _
                " Where QRHdrID = '" & Trim(strpRowID) & "' Order by pRowID "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtQRComment = DataSet.Tables(0)
            ' ==============================================================================================

            ' ======== Load Ship-To And Size Details =======================================================
            ' -- Load Inspection Report PO Item Size Break-up ------------------
            strQry = " Select QRSz.QRPOItemDtlID, QRSz.SizeID, QRSz.AvailableQty, QRSz.AcceptedQty, QRSz.ShortStockQty " & _
                " From QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemSizeDtl QRSz on QRSz.QRPOItemDtlID = QRItem.pRowID " & _
                " Where QRItem.QRHdrID = '" & Trim(strpRowID) & "' "
            ' ------------------------------------------------------------------

            ' -- Load Inspection Report PO Item Ship To Break-up ---------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRShp.QRPOItemDtlID, QRShp.ShipToID, QRShp.AvailableQty, QRShp.AcceptedQty, QRShp.ShortStockQty " & _
                " From QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRItem.pRowID " & _
                " Where QRItem.QRHdrID = '" & Trim(strpRowID) & "' "
            ' ------------------------------------------------------------------

            ' -- Load Inspection Report PO Item Ship To & Size Break-up --------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRShpSz.QRPOItemDtlID, QRShpSz.ShipToID, QRShpSz.SizeID, QRShpSz.AvailableQty, QRShpSz.AcceptedQty, QRShpSz.ShortStockQty " & _
                " From QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemShipToSizeDtl QRShpSz on QRShpSz.QRPOItemDtlID = QRItem.pRowID " & _
                " Where QRItem.QRHdrID = '" & Trim(strpRowID) & "' "
            ' ------------------------------------------------------------------

            ' -- Initialize Ship To List ---------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select Convert(char(10),'') As ShipToID, Convert(varchar(100),'') As ShipToDs, " & _
                " 0 As ShipToSeq, 0 As IsSelected Where 1=2 "
            ' ------------------------------------------------------------------


            ' -- Digitals Info -------------------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRHdrID + '~' + ISNULL(QRPOItemHdrID,'') + '~' + ISNULL(img.Title,'') As Val, img.ImageName , " & _
                " ISNULL(img.ImagePathID,'') as PathToken " & _
                " From QRPOItemDtl_Image img " & _
                " Where img.QRHdrID = '" & Trim(strpRowID) & "' " & _
                " Order by img.QRPOItemHdrID, img.ImageSqn, img.pRowID "
            ' ------------------------------------------------------------------


            DataSet = CommonFxn.GetData(strQry)
            dtSize = DataSet.Tables(0)
            dtShipTo = DataSet.Tables(1)
            dtShipToSize = DataSet.Tables(2)
            dtShipToList = DataSet.Tables(3)
            dtDigitals = DataSet.Tables(4)
            ' ==============================================================================================
        End Sub

        Private Sub BuildDocMenu()
            If CommonFxn.User.ContactType > 0 And CommonFxn.User.ContactType < 2 Then
                mnuDocPrint.DisplayVisible = False
                Exit Sub
            End If
            '' mnuDocPrint.DisplayVisible = Trim(strpRowID) <> ""
            If Not mnuDocPrint.DisplayVisible Then Exit Sub
            Dim strSql, strWhere As String

            ' --- Build Where Clause ------------------------
            strWhere = ""
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) > 0 Then strWhere = " And opt.OpenMode > 1 "
            ' -----------------------------------------------

            ' --- Load Doc List -----------------------------
            strSql = "Select 1 As id, Convert(int, null) As Parent_ID, " & _
                " Convert(nvarchar(255), N' " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~43") & "') As Title,  NULL As URLID, Convert(varchar(255), '') As URL, Convert(varchar(255), '..\sysImages\Print.jpg') As Image, 0 As Sequence " & _
                " Where 1=1 "

            If intInspectionMode < 2 Then
                strSql &= "           UNION               " & _
                    " Select Convert(int, Substring(opt.OptionID,7,3)) As id, 1 As Parent_ID, " & _
                    " Title = (Case lTrim(rTrim(opt.MoreDetails)) When '' Then lTrim(rTrim(opt.OptionName)) Else lTrim(rTrim(opt.MoreDetails)) End), " & _
                    " opt.OptionName + '|' + opt.Param As URLID, " & _
                    " (CASE opt.ApplicationCode WHEN '' THEN 'javascript:jsOpenExcelReport' ELSE 'javascript:jsOpenCrystalReport' END) + '(''' + opt.Param + ''','''  + opt.OptionID + ''',''' + (CASE WHEN opt.ApplicationCode = '' THEN '2' ELSE '0' END) + ''','' " & Trim(strpRowID) & "'',''INSP'')' As URL, " & _
                    " Convert(varchar(255), (CASE WHEN opt.ApplicationCode = '' THEN '..\sysImages\ms-excel.png' ELSE '..\sysImages\app-pdf-icon.png' END) ) As Image, Convert(int, Substring(opt.OptionID,7,3)) As Sequence " & _
                    " From OptionTable opt " & _
                    " INNER JOIN UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' And ur.OptionID = opt.OptionID " & _
                    " Where opt.ParentID Like '900084000' And opt.Applicability = 'F' " & strWhere & " "
            End If
            ' -----------------------------------------------

            strSql &= "           UNION               " & _
                " SELECT 95 As id, 1 As Parent_ID, 'Master Inspection Report with Full Details' As Title, 'INSP_REP_ENTRY_1|INSP_REP_ENTRY' As URLID, " & _
                "        'javascript:jsOpenCrystalReport(''INSP_REP_ENTRY_1'', ''" & strOptionID & "'', 0, ''" & Trim(strpRowID) & "'', ''INSP_REP_ENTRY'')' As URL,  " & _
                "        Convert(varchar(255), '..\sysImages\app-pdf-icon.png') As Image, 1 As Sequence  " & _
                "           UNION               " & _
                " SELECT 96 As id, 1 As Parent_ID, 'Inspection Report with Defects' As Title, 'INSP_REP_ENTRY_2|INSP_REP_ENTRY' As URLID, " & _
                "        'javascript:jsOpenCrystalReport(''INSP_REP_ENTRY_2'', ''" & strOptionID & "'', 0, ''" & Trim(strpRowID) & "'', ''INSP_REP_ENTRY'')' As URL, " & _
                "        Convert(varchar(255), '..\sysImages\app-pdf-icon.png') As Image, 2 As Sequence  " & _
                "           UNION               " & _
                " SELECT 97 As id, 1 As Parent_ID, 'Inspection Report Defects + Count' As Title, 'INSP_REP_ENTRY_3|INSP_REP_ENTRY' As URLID, " & _
                "        'javascript:jsOpenCrystalReport(''INSP_REP_ENTRY_3'', ''" & strOptionID & "'', 0, ''" & Trim(strpRowID) & "'', ''INSP_REP_ENTRY'')' As URL, " & _
                "        Convert(varchar(255), '..\sysImages\app-pdf-icon.png') As Image, 3 As Sequence " & _
                "           UNION               " & _
                " SELECT 98 As id, 1 As Parent_ID, 'Inspection Report(Worksheet)' As Title, 'INSP_REP_ENTRY_4|INSP_REP_ENTRY' As URLID, " & _
                "        'javascript:jsOpenCrystalReport(''INSP_REP_ENTRY_4'', ''" & strOptionID & "'', 0, ''" & Trim(strpRowID) & "'', ''INSP_REP_ENTRY'')' As URL, " & _
                "        Convert(varchar(255), '..\sysImages\app-pdf-icon.png') As Image, 4 As Sequence " & _
                "          /* UNION               " & _
                " SELECT 101 As id, 1 As Parent_ID, 'Inspection Report (Medoc)' As Title, 'INSP_REP_ENTRY_8|INSP_REP_ENTRY' As URLID, " & _
                "        'javascript:jsOpenCrystalReport(''INSP_REP_ENTRY_8'', ''" & strOptionID & "'', 0, ''" & Trim(strpRowID) & "'', ''INSP_REP_ENTRY'')' As URL, " & _
                "        Convert(varchar(255), '..\sysImages\app-pdf-icon.png') As Image, 11 As Sequence  */"
            If CommonFxn.GetOption("301021031") Then
                strSql &= "           UNION               " & _
                " SELECT 100 As id, 1 As Parent_ID, 'Inspection Report(Fabric)' As Title, 'INSP_REP_ENTRY_7|INSP_REP_ENTRY' As URLID, " & _
                "        'javascript:PrintDocs(''INSP_REP_ENTRY_7'', ''" & strpRowID & "'', ''QR'', 1)' As URL, " & _
                "        Convert(varchar(255), '..\sysImages\app-pdf-icon.png') As Image, 7 As Sequence "
            Else
                strSql &= "           UNION               " & _
                " SELECT 99 As id, 1 As Parent_ID, 'Inspection Report(Fabric)' As Title, 'INSP_REP_ENTRY_5|INSP_REP_ENTRY' As URLID, " & _
                "        'javascript:jsOpenCrystalReport(''INSP_REP_ENTRY_5'', ''" & strOptionID & "'', 0, ''" & Trim(strpRowID) & "'', ''INSP_REP_ENTRY'')' As URL, " & _
                "        Convert(varchar(255), '..\sysImages\app-pdf-icon.png') As Image, 5 As Sequence "
            End If

            DataSet = CommonFxn.GetData(strSql)
            ' -----------------------------------------------

            ' --- Clear Menu --------------------------------
            mnuDocPrint.Items.Clear()
            ' -----------------------------------------------
            Dim c1MenuItem As New C1.Web.UI.Controls.C1Menu.C1MenuItem
            ' --- Build Menu ---------------------------------

            ' --- Update -------------------------------------
            If intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~11"), "javascript:SaveData()", "../sysImages/icon_Save.gif")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Rework -------------------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~20"), "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", "../sysImages/undo.gif")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Delete -------------------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~21"), "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", "../sysImages/cross.gif")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Approve ------------------------------------
            If btnQAApproval.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~" & IIf(Not IsDBNull(dtHdr.Rows(0).Item("recApproveDt")), "23", "22")), _
                    "javascript:ClickServerSizeButton(" & Chr(34) & btnQAApproval.ClientID & Chr(34) & ")", _
                    "../sysImages/" & IIf(Not IsDBNull(dtHdr.Rows(0).Item("recApproveDt")), "Undo", "accept") & ".gif")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Fill Menu with Document List ---------------
            FrontObject.CreateC1Menu(mnuDocPrint, DataSet.Tables(0).DefaultView(), False)
            ' -----------------------------------------------
            '' mnuDocPrint.DisplayVisible = DataSet.Tables(0).Rows.Count > 0
        End Sub
#End Region

#Region " Display Data "
#Region " PO Item Details "
        Public Sub DisplayPOItemDetails()
            If Trim(dtHdr.Rows(0).Item("pRowId")) = "" Then Exit Sub
            Dim intTotalColumn, intInspStatusColumn As Integer
            Dim blnAddNew As Boolean

            blnAddNew = (intMode > 0 AndAlso intInspectionMode > 1)
            intInspStatusColumn = IIf(blnOverAllInspection, 1, 0) + IIf(blnPackagingAppearance, 1, 0) _
                + IIf(blnPackagingMeasurement, 1, 0) + IIf(blnBarcodes, 1, 0) + IIf(blnDigital, 1, 0) _
                + IIf(intPOTestReportMode < 5, 1, 0) + IIf(blnOnSiteTest, 1, 0) + IIf(blnSamplePurpose, 1, 0) _
                + IIf(blnItemMeasurement, 1, 0) + IIf(intMoreParamFormat > 0, 1, 0) + IIf(blnEnclosure, 1, 0) + IIf(blnHologram, 1, 0)


            intTotalColumn = 17 + IIf(intInspectionMode > 3, 1, 0) + IIf(intInspectionMode <> 1, 2, 0) _
            + IIf(blnShowCartons, 2 + IIf(intInspectionMode > 1, 1, 0) + IIf(int2InspectCartons <> 9, 1, 0), 0) _
            + IIf(blnWorkmanship, 4 + IIf(intInspectionMode < 4, 3, 0), 0) + intInspStatusColumn + IIf(blnAddNew, 1, 0)


            ' ========= PO Item Details ======================================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' ---- Title --------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' class='BorderLeftSilver BorderTopSilver BorderBottomWhite questext2 Bold SmallCaps' colspan='" & (intTotalColumn - 1) + IIf(blnApplicablility, -17, 0) & "'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~100") & "&nbsp;</td>") '=================BY VIJAY ==============================
            Response.Write("<td nowrap align='right' " & IIf((blnApplicablility), "Colspan='2'", "") & " class='BorderRightSilver BorderTopSilver BorderBottomWhite' valign='middle'>&nbsp;") '=================BY VIJAY ==============================
            If intMode > 0 Then Response.Write("<input type='button' id='btnAddPODetails' name='btnAddPODetails' class='InputTopButton AncHomePage' value='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01") & "' onclick=javascript:OpenPOItemHelp('') />")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            ' ---- Column Heading -----------------------------------------
            ' Row 1
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap width='1%' rowspan='3' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
            Response.Write("<td nowrap colspan='" & IIf(intInspectionMode > 3, 1, 0) + IIf(intInspectionMode = 1, 8, 10) & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~101") & "</td>")
            Response.Write("<td nowrap colspan='8' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~102") & "</td>")
            If (blnApplicablility = False) Then '=================BY VIJAY ==============================
                If blnWorkmanship Then Response.Write("<td nowrap colspan='" & IIf(intInspectionMode < 4, 7, 4) & "' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~103") & "</td>")
            End If
            If (blnApplicablility = False) Then '=================BY VIJAY ==============================
                If blnShowCartons Then Response.Write("<td nowrap colspan='" & (2 + IIf(intInspectionMode > 1, 1, 0) + IIf(int2InspectCartons <> 9, 1, 0)) & "' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~104") & "</td>")
            End If
            If (blnApplicablility = False) Then '=================BY VIJAY ==============================
                If intInspStatusColumn > 0 Then
                    Response.Write("<td nowrap colspan='" & intInspStatusColumn & "' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~105") & "</td>")
                End If
            End If
            If (blnApplicablility = True) Then '=================BY VIJAY ==============================
                If intInspFabricColumn > 0 Then
                    Response.Write("<td nowrap colspan='" & intInspFabricColumn & "' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>" & "Fabric Inspection" & "</td>")
                End If
            End If
            If blnAddNew Then Response.Write("<td nowrap width='1%' rowspan='3' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>&nbsp;</td>")
            Response.Write("</tr>")

            ' Row 2
            Response.Write("<tr height='22'>")
            If intInspectionMode > 3 Then
                Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~110"), " ", "<br/>") & "</td>")
            End If
            If intInspectionMode < 1 Then
                Response.Write("<td align='center' valign='middle' nowrap rowspan='2' colspan='2' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~525"), " ", "<br/>") & "</td>")
            End If
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' colspan='5' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~51"), " ", "<br/>") & "</td>")

            If intInspectionMode > 1 Then
                Response.Write("<td align='center' valign='middle' nowrap rowspan='2' colspan='2' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~525"), " ", "<br/>") & "</td>")
            End If
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~111"), " ", "<br/>") & "</td>")
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~112"), " ", "<br/>") & "</td>")
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~113"), " ", "<br/>") & "</td>")

            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(intInspectionMode < 4, "120", "121")), " ", "<br/>") & "</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528"), " ", "<br/>") & "</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122"), " ", "<br/>") & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123"), " ", "<br/>") & "</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~124"), " ", "<br/>") & "</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~125"), " ", "<br/>") & "</td>") 'Short Stock<br />Qty
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~126"), " ", "<br/>") & "</td>") 'Inspect<br />Later

            If (blnApplicablility = False) Then '=================BY VIJAY ==============================
                If blnWorkmanship Then
                    If intInspectionMode < 4 Then
                        Response.Write("<td nowrap width='2%' colspan='2' rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~130"), " ", "<br/>") & "</td>") ' To Inspect
                        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~131"), " ", "<br/>") & "</td>") ' Inspected
                    End If

                    Response.Write("<td nowrap colspan='3' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~132"), " ", "<br/>") & "</td>") ' Defects
                    Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~129"), " ", "<br/>") & "&nbsp;</td>") ' result
                End If
            End If
            If (blnApplicablility = False) Then '=================BY VIJAY ==============================
                If blnShowCartons Then
                    If intInspectionMode > 1 Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~140"), " ", "<br/>") & "</td>") ' Packed
                    Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122"), " ", "<br/>") & "</td>") ' Available
                    If int2InspectCartons <> 9 Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~130"), " ", "<br/>") & "</td>") ' To Inspect
                    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~131"), " ", "<br/>") & "</td>") 'Inspected
                End If
            End If
            If (blnApplicablility = False) Then '=================BY VIJAY ==============================
                If intInspStatusColumn > 0 Then
                    If blnPackagingAppearance Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~150"), " ", "<br/>") & "</td>")
                    If blnPackagingMeasurement Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~151"), " ", "<br/>") & "</td>") ' Packaging-Measurement, Weight and Quantity
                    If blnBarcodes Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~152"), " ", "<br/>") & "</td>") ' Barcode
                    If blnDigital Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~153"), " ", "<br/>") & "</td>") ' Digitals Uploaded
                    If blnEnclosure Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Enclosures </br> Uploaded</td>") ' Enclosure Count
                    If intPOTestReportMode < 5 Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~154"), " ", "<br/>") & "</td>") ' Test Reports
                    If blnOnSiteTest Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~155"), " ", "<br/>") & "</td>") ' On-Site Tests
                    If blnSamplePurpose Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~156"), " ", "<br/>") & "</td>") ' Sample Purpose

                    If blnItemMeasurement Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~157"), " ", "<br/>") & "</td>") ' Measurements
                    If intMoreParamFormat > 0 Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158"), " ", "<br/>") & "</td>") ' More Parameter
                    If blnOverAllInspection Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~159"), " ", "<br/>") & "</td>") ' Overall Inspection Result

                End If
            End If
            If (blnApplicablility) Then Response.Write("<td nowrap rowspan='2' colspan='2' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>" & "Fabric Inspection </br> Status" & "</td>") ' Overall Inspection Result  '=================BY VIJAY ==============================
            'Added By Vivek Singh 07-Nov-2015
            If blnHologram Then
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>&nbsp;Hologram No.&nbsp;</td>") ' HoloGram 
            End If
            Response.Write("</tr>")

            ' Row 3
            Response.Write("<tr height='22'>")

            ' Include Checkbox
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>")
            If intMode > 0 And dtItemHdr.Rows.Count > 1 Then
                Response.Write("<input type='checkbox' name='chkIncludeAllPOItem' id='chkIncludeAllPOItem' value='1' onclick='SetAllIncludeItem(this.checked)' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            ' Order Qty
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>")
            If intMode > 0 Then
                Response.Write("&nbsp;<img style='cursor: pointer' onclick='javascript:CopyPOQty()' alt='" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~70"), " ", "<br/>") & "' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/redo.gif' name='imgCopy' TabIndex='83' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            ' Accepted Qty
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>")
            Response.Write("<input type='checkbox' id='chkAutoFillAcceptedQty' name='chkAutoFillAcceptedQty' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillAcceptedQty") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(2)' />")
            Response.Write("</td>")

            ' Further Inspection Reqd
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>")
            If intMode > 0 And dtItemHdr.Rows.Count > 1 Then
                Response.Write("<input type='checkbox' name='chkAllFurtherInspectionReqd' id='chkAllFurtherInspectionReqd' value='1' onclick='SetAllFurtherInspectionReqd(this.checked)' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            If (blnApplicablility = False) Then '=================BY VIJAY ==============================
                If blnWorkmanship Then
                    If intInspectionMode < 4 Then
                        ' Inspected Qty
                        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall' " & IIf(blnWorkmanship, "", "style= 'display:none'") & " >")
                        Response.Write("<input type='checkbox' id='chkAutoFillInspectedQty' name='chkAutoFillInspectedQty' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillQty") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(0)' />")
                        Response.Write("</td>")
                    End If

                    ' Critical Defects
                    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~133"), " ", "<br/>") & "<br />") 'Critical
                    Response.Write("<input type='text' id='txtCriticalDefectsAllowed' name='txtCriticalDefectsAllowed' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("CritialDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(intAQLFormula > 0, "visibility:hidden;", "") & "' />")
                    Response.Write("</td>")

                    ' Major Defects
                    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~134"), " ", "<br/>") & "<br />") ' Major
                    Response.Write("<input type='text' id='txtMajorDefectsAllowed' name='txtMajorDefectsAllowed' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("MajorDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(intAQLFormula > 0, "visibility:hidden;", "") & "' />")
                    Response.Write("</td>")

                    ' Minor Defects
                    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~135"), " ", "<br/>") & "<br />") 'Minor
                    Response.Write("<input type='text' id='txtMinorDefectsAllowed' name='txtMinorDefectsAllowed' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("MinorDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(intAQLFormula > 0, "visibility:hidden;", "") & "' />")
                    Response.Write("</td>")
                End If
            End If
            If (blnApplicablility = False) Then '=================BY VIJAY ==============================

                If blnShowCartons Then
                    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkAutoFillCarton' name='chkAutoFillCarton' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillCarton") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(1)' />")
                    Response.Write("</td>")
                End If
            End If
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            ' ==== Details Band =================================================================================
            Dim blnSizeBreakUP, blnShipToBreakUP, blnShowCommercialInfo As Boolean
            Dim strQRPOItemHdrID, strPODtlRowID, strPONo, strLastPONo, strItemRef, strItem, strLastItem, strItemDs, strLastItemDs, strColor, strLastColor, strBaseMatID, strLastBaseMatID, _
                    strValue, strValue2, strCaptionConfigPrefix, strUserSelectionAnchor, sPOStatus, sItemStatus, strToolTip, strItemBody As String
            Dim intLoop0, intLoop1, intTargetFail, intVal1, intVal2 As Integer
            Dim dblVal As Double

            strPONo = "" : strLastPONo = "" : strItemRef = "" : strValue = "" : sPOStatus = "" : sItemStatus = "" : strToolTip = "" : strUserSelectionAnchor = ""

            intTargetFail = 0 : intLoop = 0 : intLoop0 = 0 : intLoop1 = 0
            While intLoop < dtItemHdr.Rows.Count
                strQRPOItemHdrID = Trim(dtItemHdr.Rows(intLoop).Item("QRPOItemHdrID"))
                intLoop1 = 0
                strItem = "" : strLastItem = "" : strItemDs = "" : strLastItemDs = "" : strColor = "" : strLastColor = "" : strBaseMatID = "" : strLastBaseMatID = ""

                Do While intLoop < dtItemHdr.Rows.Count AndAlso Trim(dtItemHdr.Rows(intLoop).Item("QRPOItemHdrID")) = Trim(strQRPOItemHdrID)

                    strPODtlRowID = Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID"))
                    strUserSelectionAnchor = "javascript:OpenQRItemDtl(" & intLoop & ", " & Chr(34) & "####" & Chr(34) & ", " & Chr(34) & "@@@@" & Chr(34) & ")"

                    ' -- Compute Size Break-up string -----------
                    blnSizeBreakUP = blnShowSizeQty AndAlso Val(dtItemHdr.Rows(intLoop).Item("IsSize")) > 0 AndAlso Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")) <> ""
                    blnShipToBreakUP = blnShowShipToQty AndAlso dtItemHdr.Rows(intLoop).Item("ShipToCount") > 0
                    strCaptionConfigPrefix = "76~" & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) < 50, "21", "31") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015", "301015") & "044")
                    ' -------------------------------------------
                    ' PO No.
                    sPOStatus = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                    sItemStatus = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, False, DictionaryCaption.LanguageType.BaseAndSecondLanguage)

                    If Trim(dtItemHdr.Rows(intLoop).Item("PONO")) = "" Then
                        strPONo = Trim(dtItemHdr.Rows(intLoop).Item("IIPONo"))
                    Else
                        strPONo = Mid(Trim(dtItemHdr.Rows(intLoop).Item("PONO")), 1, 30)
                        If Len(Trim(dtItemHdr.Rows(intLoop).Item("PONO"))) > 30 Then strPONo &= "..."
                    End If

                    strItemRef = IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
                    If Trim(strItemRef) = "" Then
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            strItemRef = Trim(dtItemHdr.Rows(intLoop).Item("ItemNo"))
                        Else
                            strItemRef = FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)
                        End If
                    End If
                    strItem = strItemRef
                    If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemRef &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))

                    ' ------ Build Tooltip Text --------------------------------------------------
                    strItemBody = ""
                    If Trim(dtItemHdr.Rows(intLoop).Item("PONO")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("PONO")), "'", "&#039;") & "<br />"
                    strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtItemHdr.Rows(intLoop).Item("IIPONO")) & "<br />"
                    strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("POID")), 3) & "<br />"
                    If Val(dtItemHdr.Rows(intLoop).Item("POType")) < 50 And Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoop).Item("ProductSize")) <> "" Then strItemBody &= "<b>Product Size:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ProductSize")), "'", "&#039;") & "<br />"
                    If (Val(dtItemHdr.Rows(intLoop).Item("POType")) < 20 Or Val(dtItemHdr.Rows(intLoop).Item("POType")) > 30) And Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)), "'", "&#039;")
                    If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemBody &= " (" & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")), "'", "&#039;") & ")"
                    strItemBody &= "<br /><br />"

                    If dtItemHdr.Rows(intLoop).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtItemHdr.Rows(intLoop).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoop).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ProjectNameDescr")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoop).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("POCategoryDescr")), "'", "&#039;") & "<br />"
                    If dtItemHdr.Rows(intLoop).Item("POStatus") > 0 Then
                        strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>PO is " & IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "50", "Cancelled", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "70", "Approved", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "20", "On Hold", IIf(IsPOApprovalEnabled, "Pending", "In-progress"))))) & "</b></span><br />"
                    End If
                    If dtItemHdr.Rows(intLoop).Item("ItemStatus") > 0 Then
                        strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>Item is " & IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "50", "Cancelled", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                    End If
                    strItemBody &= "<br />"

                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("EndDt")) Then strItemBody &= "<b>TnA End Date:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt"), intDtFormat, True, False) & "<br />"
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) Then
                        strItemBody &= "<span class=ErrorMessage>" _
                            & "<b>" & FrontObject.ConvertInt2String(dtItemHdr.Rows(intLoop).Item("NoOfExtension")) & " Extention:</b> " _
                            & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, False) _
                            & "</span><br />"
                    End If
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<br />"
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ShipTargetDt"), intDtFormat, True, False) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt")) Then
                        strItemBody &= "<span " & IIf(IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                    End If
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "<br />"

                    strToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        strToolTip = "title='header=[" & Replace(strPONo, "'", "&#039;") & "&nbsp;-&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" & "] " _
                            & "body=[<span>" & strItemBody & "</span>]'"
                    End If
                    ' ----------------------------------------------------------------------------
                    Response.Write("<tr>")
                    Response.Write("<td " & strToolTip & " width='1%' align='right' valign='middle' class='BorderLeftSilver BorderRight BorderTop yellow' >" & (intLoop + 1) & ".")
                    Response.Write("<input type='hidden' name='hdItemRowID_" & intLoop & "' id='hdItemRowID_" & intLoop & "' value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "' />")
                    Response.Write("<input type='hidden' name='hdQRPOItemHdrID_" & intLoop & "' id='hdQRPOItemHdrID_" & intLoop & "' value='" & strQRPOItemHdrID & "' />")
                    Response.Write("<input type='hidden' name='hdQLinkedHeaderIndex_" & intLoop & "' id='hdQLinkedHeaderIndex_" & intLoop & "' value='" & intLoop0 & "' />")
                    Response.Write("<input type='hidden' name='hdPOItemDtlRowID_" & intLoop & "' id='hdPOItemDtlRowID_" & intLoop & "' value='" & Trim(dtItemHdr.Rows(intLoop).Item("POItemDtlRowID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPOTnARowID_" & intLoop & "' id='hdPOTnARowID_" & intLoop & "' value='" & Trim(dtItemHdr.Rows(intLoop).Item("POTnARowID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPOTnAEstimatedDt_" & intLoop & "' id='hdPOTnAEstimatedDt_" & intLoop & "' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EstimatedDt")) & "' />")
                    Response.Write("<input type='hidden' name='hdItemPONo_" & intLoop & "' id='hdItemPONo_" & intLoop & "' value='" & strPONo & "' />")
                    Response.Write("<input type='hidden' name='hdItemRefNo_" & intLoop & "' id='hdItemRefNo_" & intLoop & "' value='" & strItemRef & "' />")
                    Response.Write("<input type='hidden' name='hdMRName_" & intLoop & "' id='hdMRName_" & intLoop & "' value='" & Replace(dtItemHdr.Rows(intLoop).Item("MRName"), "'", "&#39;") & "' />")
                    Response.Write("</td>")

                    strColor = Trim(dtItemHdr.Rows(intLoop).Item("ColorID"))
                    If intInspectionMode > 3 Then
                        strValue = ""
                        strBaseMatID = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterialID"))
                        If strLastBaseMatID <> strBaseMatID Then
                            strValue = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterialDs"))
                            If Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo")) <> "" Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo"))
                            If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                        ElseIf intInspectionMode = 5 AndAlso strLastColor <> strColor AndAlso Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then
                            If Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo")) <> "" AndAlso Trim(strLastItem) <> Trim(strItem) Then strValue = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo"))
                            strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                        ElseIf Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo")) <> "" AndAlso Trim(strLastItem) <> Trim(strItem) Then
                            strValue = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo"))
                        End If
                        Response.Write("<td " & strToolTip & " width='1%' align='left' valign='middle' class='BorderRight " & IIf(strLastBaseMatID <> strBaseMatID, "BorderTop", "") & " yellow questext2'>")
                        If Trim(strValue) <> "" Then
                            Response.Write(Trim(strValue))
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If

                    If intInspectionMode < 1 Then
                        ' PO No.
                        Response.Write("<td " & strToolTip & " width='1%' align='left' valign='middle' class='" & IIf(strLastPONo <> strPONo, "BorderTop", "") & " yellow' >")
                        If strLastPONo <> strPONo Then
                            strValue = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                            Response.Write("<img src='" & strValue & "' title='" & sPOStatus & "' alt='" & sPOStatus & "' />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        Response.Write("<td " & strToolTip & " align='left' valign='middle' class='BorderRight " & IIf(strLastPONo <> strPONo, "BorderTop", "") & " yellow' >")
                        If strLastPONo <> strPONo Then
                            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>" & strPONo & "</a>")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If


                    ' Hot Status
                    Response.Write("<td " & strToolTip & " nowrap width='1%' align='right' valign='middle' class='" & IIf(strLastItem <> strItem, "BorderTop", "") & " yellow'>")
                    If strLastItem <> strItem Then
                        Response.Write("<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~19") & "' src='" & POFxn.GetPOItemVisibilityIcon(Val(dtItemHdr.Rows(intLoop).Item("HotStatus"))) & "' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' PO Item Status
                    Response.Write("<td " & strToolTip & " nowrap width='1%' align='right' valign='middle' class=' " & IIf(strLastItem <> strItem, "BorderTop", "") & " yellow'>")
                    If strLastItem <> strItem Then
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, False)
                        Response.Write("<img src='" & strValue & "' title='" & sItemStatus & "' alt='" & sItemStatus & "' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Item Reference
                    strValue = ""
                    If strLastItem <> strItem Then
                        strValue2 = IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
                        strValue = strValue2
                        If Trim(strValue2) <> "" Then strValue &= " ("
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            strValue &= Trim(dtItemHdr.Rows(intLoop).Item("ItemNo"))
                        Else
                            strValue &= FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)
                        End If
                        If Trim(strValue2) <> "" Then strValue &= ")"

                        If intInspectionMode < 4 AndAlso Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr"))
                        If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                        If Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")) = "" AndAlso Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr")) <> "" Then
                            strValue &= ", " & Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr"))
                        End If
                    ElseIf intInspectionMode = 3 AndAlso strLastColor <> strColor AndAlso Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then
                        strValue = Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                    End If
                    Response.Write("<td " & strToolTip & " colspan='2' align='left' valign='middle' class='BorderRight  " & IIf(strLastItem <> strItem, "BorderTop", "") & " yellow'>")
                    If Trim(strValue) <> "" Then
                        Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
                        Response.Write(strValue & "</a>")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Item Description
                    strItemDs = Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr"))
                    If Trim(strItemDs) = "" Then strItemDs = Trim(dtItemHdr.Rows(intLoop).Item("ItemDescr"))

                    Response.Write("<td " & strToolTip & " align='left' valign='middle' class='BorderRight " & IIf(strLastItemDs <> strItemDs, "BorderTop", "") & " yellow'>")
                    If strLastItemDs <> strItemDs Then
                        Response.Write("<a id='ancItemDescr' name='ancItemDescr' href='" & strUserSelectionAnchor & "' class='AncHomePage'>" & strItemDs & "</a>")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("<input type='hidden' name='hdItemDescr_" & intLoop & "' id='hdItemDescr_" & intLoop & "' value='" & strItemDs & "' />")
                    Response.Write("</td>")

                    If intInspectionMode > 1 Then
                        ' PO No.
                        Response.Write("<td " & strToolTip & " width='1%' align='left' valign='middle' class='" & IIf(intLoop1 < 1 OrElse strLastPONo <> strPONo, "BorderTop", "") & " yellow' >")
                        If intLoop1 < 1 OrElse strLastPONo <> strPONo Then
                            strValue = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                            Response.Write("<img src='" & strValue & "' title='" & sPOStatus & "' alt='" & sPOStatus & "' />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        Response.Write("<td " & strToolTip & " align='left' valign='middle' class='BorderRight " & IIf(intLoop1 < 1 OrElse strLastPONo <> strPONo, "BorderTop", "") & " yellow'>")
                        If intLoop1 < 1 OrElse strLastPONo <> strPONo Then
                            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>" & strPONo & "</a>")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If

                    ' Target Date
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("EstimatedDt")) Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EstimatedDt"), intDtFormat, True, False)
                    ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ExFactory")) Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory"), intDtFormat, True, False)
                    ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt"), intDtFormat, True, False)
                    ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ShipTargetDt")) Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt"), intDtFormat, True, False)
                    ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ConfirmDelDt")) Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt"), intDtFormat, True, False)
                    ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("DeliveryDt")) Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("DeliveryDt"), intDtFormat, True, False)
                    ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("BuyerPODt")) Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("BuyerPODt"), intDtFormat, True, False)
                    Else
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ReciptDate"), intDtFormat, True, False)
                    End If

                    '' PO TnA Target
                    Response.Write("<td " & strToolTip & " nowrap align='center' valign='middle' class='BorderRight BorderTop questext2 yellow'>")
                    If Trim(dtItemHdr.Rows(intLoop).Item("POTnARowID")) = "" Then
                        intTargetFail = 0
                        strValue2 = "jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")"
                    Else
                        intTargetFail = IIf(dtItemHdr.Rows(intLoop).Item("TnANotDoneCount") > 0, 1, 0)
                        strValue2 = "jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POItemDtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302016000", "301016000") & Chr(34) & ")"
                    End If
                    Response.Write("<a href='javascript:" & Trim(strValue2) & "' class='" & IIf(intTargetFail > 0, "ErrorMessage", "questions") & "'>")
                    Response.Write(strValue & "</a>")
                    Response.Write("<input type='hidden' name='hdTarget_" & intLoop & "' id='hdTarget_" & intLoop & "' value='" & intTargetFail & "' />")
                    Response.Write("<input type='hidden' name='hdPOStatus_" & intLoop & "' id='hdPOStatus_" & intLoop & "' value='" & dtItemHdr.Rows(intLoop).Item("POItemStatus") & "' />")

                    If iRule_POTnATargetDate < 1 Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt"))
                    ElseIf iRule_POTnATargetDate < 2 Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("LatestDelDt"))
                    ElseIf iRule_POTnATargetDate < 3 Then
                        strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ETD"))
                    Else : strValue = ""
                    End If
                    Response.Write("<input type='hidden' name='hdTnAEndDt_" & intLoop & "' id='hdTnAEndDt_" & intLoop & "' value='" & strValue & "' />")
                    Response.Write("&nbsp;</td>")

                    ''  Latest Delivery Date
                    Response.Write("<td " & strToolTip & " nowrap align='center' valign='middle' class='BorderRight BorderTop questext2 yellow'>")
                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
                    Response.Write(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("LatestDelDt"), intDtFormat, True, False) & "</a>")
                    Response.Write("</td>")

                    '' Shiv via
                    Response.Write("<td " & strToolTip & " nowrap align='center' valign='middle' class='BorderRight BorderTop questext2 yellow'>")
                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
                    Response.Write(Trim(dtItemHdr.Rows(intLoop).Item("ShipVia")) & "</a>")
                    Response.Write("</td>")

                    ' IsSelected
                    Response.Write("<td " & strToolTip & " width='1%' align='right' valign='middle' class='BorderRight BorderTop'>")
                    Response.Write("<input type='checkbox' id='chkIncludePOItem_" & intLoop & "' name='chkIncludePOItem_" & intLoop & "' value='1' " & _
                        " " & IIf(intMode > 0, " onclick='CalculateQuantityTotal(1)' ", " disabled ") & " " & _
                        " " & IIf(dtItemHdr.Rows(intLoop).Item("IsSelected") > 0, " checked ", "") & " />")
                    Response.Write("</td>")

                    ' Order Qty
                    Response.Write("<td " & strToolTip & " align='right' valign='middle' class='BorderRight BorderTop yellow'>")
                    If intInspectionMode < 4 Then
                        Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
                    Else
                        Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("ItemID") & Chr(34) & ")' class='questions'>")
                    End If
                    Response.Write(Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "</a>")
                    Response.Write("<input type='hidden' name='hdOrderQty_" & intLoop & "' id = 'hdOrderQty_" & intLoop & "' value='" & dtItemHdr.Rows(intLoop).Item("OrderQty") & "' >")
                    Response.Write("</td>")

                    ' Inspected-T-D
                    Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop questext2 yellow'>")

                    If dtItemHdr.Rows(intLoop).Item("OtherQualityReportCount") > 0 Then
                        Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "HIS" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POItemDtlRowID") & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ")' class='AncHomePage'>")
                    End If
                    Response.Write("" & Format(dtItemHdr.Rows(intLoop).Item("EarlierInspected"), "0.####") & "</a>")
                    Response.Write("<input type='hidden' name='hdEarlierInspected_" & intLoop & "' id = 'hdEarlierInspected_" & intLoop & "' value='" & dtItemHdr.Rows(intLoop).Item("EarlierInspected") & "' >")
                    Response.Write("</td>")

                    ' Available Qty
                    Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop' id='tdSzHd_" & Trim(strPODtlRowID) & "_" & intLoop & "'>")
                    If intLoop1 < 1 Then
                        dblVal = FrontObject.ComputeDataTable(dtItemHdr, "SUM(AvailableQty)", "QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "'")
                        Response.Write("<input type='hidden' id='txtItemHeaderAvailableQty_" & intLoop0 & "' name='txtItemHeaderAvailableQty_" & intLoop0 & "'value='" & Format(dblVal, "0.####") & "' />")
                        Response.Write("<input type='hidden' id='txtItemHeaderAvailableQty2_" & intLoop0 & "' name='txtItemHeaderAvailableQty2_" & intLoop0 & "'value='" & Format(dblVal, "0.####") & "' />")
                    End If
                    strValue = "<input type='text' id='txtAvailableQty_" & intLoop & "' name='txtAvailableQty_" & intLoop & "' " & _
                        " value='" & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "0.####") & "' " & _
                        " " & IIf(intMode = 0 Or blnSizeBreakUP Or blnShipToBreakUP, " readonly ", " onchange='OnAvailableQtyChanged(" & intLoop & ", 0)' ") & " " & _
                        " " & IIf((blnSizeBreakUP Or blnShipToBreakUP) And False, " onfocus='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intLoop & ", 1)' ", "") & " " & _
                        " " & IIf(blnSizeBreakUP Or blnShipToBreakUP, " onclick='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intLoop & ", -1)' ", "") & " " & _
                        " style='width: 100%;text-align:right; background-color: transparent; " & _
                            " " & IIf(dtItemHdr.Rows(intLoop).Item("AvailableQty") > (dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected")), "color:#ef5518", "") & "' " & _
                        " class='InputNoBorder questext2' />"
                    Response.Write(strValue)
                    Response.Write("<input type='hidden' id='hdSizeBreakUP_" & intLoop & "' name='hdSizeBreakUP_" & intLoop & "' value='" & IIf(blnSizeBreakUP, "1", "0") & "' />")
                    Response.Write("<input type='hidden' id='hdShipToBreakUP_" & intLoop & "' name='hdShipToBreakUP_" & intLoop & "' value='" & IIf(blnShipToBreakUP, "1", "0") & "' />")
                    Response.Write("</td>")

                    ' Accepted Qty
                    Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop'>")
                    If intLoop1 < 1 Then
                        dblVal = FrontObject.ComputeDataTable(dtItemHdr, "SUM(AcceptedQty)", "QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "'")
                        Response.Write("<input type='hidden' id='txtItemHeaderAcceptedQty_" & intLoop0 & "' name='txtItemHeaderAcceptedQty_" & intLoop0 & "'value='" & Format(dblVal, "0.####") & "' />")
                    End If
                    strValue = "<input type='text' id='txtAcceptedQty_" & intLoop & "' name='txtAcceptedQty_" & intLoop & "' " & _
                        " value='" & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "0.####") & "' onchange='OnAcceptedQtyChanged(" & intLoop & ", 0)' " & _
                        " " & IIf(intMode = 0 Or blnSizeBreakUP Or blnShipToBreakUP Or dtHdr.Rows(0).Item("AutoFillAcceptedQty") > 0, " readonly ", "") & " " & _
                        " " & IIf(blnSizeBreakUP Or blnShipToBreakUP, " onclick='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intLoop & ", -1)' ", "") & " " & _
                        " style='width: 100%;text-align:right; background-color: transparent;" & _
                            " " & IIf(dtItemHdr.Rows(intLoop).Item("AcceptedQty") > (dtItemHdr.Rows(intLoop).Item("AvailableQty")), "color:#ef5518", "") & "' " & _
                        " class='InputNoBorder questext2' />"
                    Response.Write(strValue)
                    Response.Write("<input type='hidden' id='hdPOMstPackQty_" & intLoop & "' name='hdPOMstPackQty_" & intLoop & "' value='" & Val(dtItemHdr.Rows(intLoop).Item("POMstPackQty")) & "' />")
                    Response.Write("</td>")

                    ' Short Qty
                    dblVal = dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected") - dtItemHdr.Rows(intLoop).Item("AcceptedQty")
                    Response.Write("<td width='1%' align='right' valign='middle' class='BorderRight BorderTop yellow'>")
                    Response.Write("<input type='text' id='txtBalToInspectQty_" & intLoop & "' name='txtBalToInspectQty_" & intLoop & "' " _
                        & " readonly value='" & IIf(dblVal < 0, 0, Format(dblVal, "0.####")) & "' " _
                        & " style='width:60px;text-align:right; background-color: transparent;" _
                        & " " & IIf(dblVal > 0 And dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") < 1, "color:#ef5518", "") & "' " _
                        & " class='InputNoBorder questext2' />")
                    Response.Write("</td>")

                    ' Short Stock Qty
                    Response.Write("<td width='1%' align='right' valign='middle' class='BorderRight BorderTop'>")
                    If intLoop1 < 1 Then
                        dblVal = FrontObject.ComputeDataTable(dtItemHdr, "SUM(ShortStockQty)", "QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "'")
                        Response.Write("<input type='hidden' id='txtItemHeaderShortStockQty_" & intLoop0 & "' name='txtItemHeaderShortStockQty_" & intLoop0 & "'value='" & Format(dblVal, "0.####") & "' />")
                    End If
                    Response.Write("<input type='text' id='txtShortStockQty_" & intLoop & "' name='txtShortStockQty_" & intLoop & "' " & _
                        " value='" & Format(dtItemHdr.Rows(intLoop).Item("ShortStockQty"), "0.####") & "' " & _
                        " onchange='OnShortStockQtyChanged(" & intLoop & ", 0)' " & _
                        " " & IIf(intMode = 0 Or blnSizeBreakUP Or blnShipToBreakUP, " readonly ", "") & " " & _
                        " " & IIf(blnSizeBreakUP Or blnShipToBreakUP, " onclick='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intLoop & ", -1)' ", "") & " " & _
                        " style='width:100%; text-align:right; background-color:transparent;' class='InputNoBorder questext2' />")
                    Response.Write("</td>")

                    ' Inspect Later
                    Response.Write("<td align='center' valign='middle' class='BorderRightSilver BorderTop'>&nbsp;")
                    Response.Write("<input type='hidden' id='hdFurtherInspectionReqd_" & intLoop & "' name='hdFurtherInspectionReqd_" & intLoop & "' value='" & Val(dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd")) & "' />")
                    Response.Write("<input type='checkbox' id='chkFurtherInspectionReqd_" & intLoop & "' name='chkFurtherInspectionReqd_" & intLoop & "' value='1' " _
                        & " " & IIf(intMode > 0, " onclick='SetFurtherInspectionReqd(" & intLoop & ")' ", " disabled ") & " " _
                        & " " & IIf(Val(dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd")) > 0, " checked ", "") & " />")
                    Response.Write("</td>")

                    If (blnApplicablility = False) Then '=================BY VIJAY ==============================

                        If blnWorkmanship Then
                            If intInspectionMode < 4 Then
                                ' ------------- Inspect Qty -----------------------------------
                                ' Sample Size Code
                                Response.Write("<td width='1%' align='right' valign='middle' class='" & IIf(intLoop1 < 1, "BorderTop", "") & " yellow' >")
                                If intLoop1 < 1 Then
                                    Response.Write("<input type='text' id='txtItemSampleSizeCodeDescr_" & intLoop0 & "' name='txtItemSampleSizeCodeDescr_" & intLoop0 & "' " _
                                        & " readonly value='" & Trim(dtItemHdr.Rows(intLoop).Item("SampleSizeDescr")) & "' " _
                                        & " class='InputNoBorder questext2 yellow' " _
                                        & " style='width:20px;text-align:center;" & IIf(intAQLFormula < 1, "visibility:hidden", "") & "' />")
                                    Response.Write("<input type='hidden' id='hdItemSampleCodeID_" & intLoop0 & "' name='hdItemSampleCodeID_" & intLoop0 & "' value='" & Trim(dtItemHdr.Rows(intLoop).Item("SampleCodeID")) & "' />")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")

                                ' To Inspect Qty
                                intVal1 = 0 : intVal2 = 0
                                If intLoop1 < 1 Then
                                    intVal1 = Val(dtItemHdr.Rows(intLoop).Item("AllowedInspectionQty"))
                                    intVal2 = Val(dtItemHdr.Rows(intLoop).Item("InspectedQty"))
                                End If
                                Response.Write("<td width='1%' align='right' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow' >")
                                If intLoop1 < 1 Then
                                    Response.Write("<input type='text' id='txtToInspectQty_" & intLoop0 & "' name='txtToInspectQty_" & intLoop0 & "' " _
                                        & " readonly value='" & Format(intVal1, "0.####") & "' " _
                                        & " class='InputNoBorder questext2 yellow' style='width:50px;text-align:right;' />")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")

                                ' Inspected Qty
                                Response.Write("<td align='right' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & "' >")
                                If intLoop1 < 1 Then
                                    Response.Write("<input type='text' id='txtInspectedQty_" & intLoop0 & "' name='txtInspectedQty_" & intLoop0 & "' " _
                                        & " value='" & Format(intVal2, "0.####") & "' " _
                                        & " " & IIf(intMode > 0 And dtHdr.Rows(0).Item("AutoFillQty") = 0, " ", "readonly") & " " _
                                        & " onchange='CalculateInspectedQtyTotal()' " _
                                        & " class='InputNoBorder questext2' " _
                                        & " style='width:100%;text-align:right;" & IIf(intVal1 > intVal2, "Color:#ef5518'", "'") & " />")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If
                            ' -------------------------------------------------------------

                            ' ------------- Defects ---------------------------------------
                            ' Critical Defects
                            Response.Write("<td align='right' valign='middle' class='BorderRight  " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow'>")
                            If intLoop1 < 1 Then
                                intVal1 = Val(dtItemHdr.Rows(intLoop).Item("CriticalDefect"))
                                intVal2 = Val(dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed"))
                                Response.Write("<input type='text' id='txtAncCriticalDefect_" & intLoop0 & "' name='txtAncCriticalDefect_" & intLoop0 & "' " _
                                    & " value='" & Format(intVal1, "0") & IIf(intAQLFormula > 0, "/" & Format(intVal2, "0"), "") & "' " _
                                    & " readonly onclick='" & strUserSelectionAnchor & "' " _
                                    & " class='InputNoBorder AncHomePage' " _
                                    & " style='width: 100%;text-align:center;cursor:pointer;background-color:transparent;" & IIf(intAQLFormula > 0 AndAlso intVal1 > intVal2, "Color:#ef5518", "") & "' />")
                                Response.Write("<input type='hidden' id='hdItemCriticalDefect_" & intLoop0 & "' name='hdItemCriticalDefect_" & intLoop0 & "' value='" & intVal1 & "' />")
                                Response.Write("<input type='hidden' id='hdItemCriticalDefectsAllowed_" & intLoop0 & "' name='hdItemCriticalDefectsAllowed_" & intLoop0 & "' value='" & intVal2 & "' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            ' Major Defects
                            Response.Write("<td align='right' valign='middle' class='BorderRight  " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow' >")
                            If intLoop1 < 1 Then
                                intVal1 = Val(dtItemHdr.Rows(intLoop).Item("MajorDefect"))
                                intVal2 = Val(dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed"))
                                Response.Write("<input type='text' id='txtAncMajorDefect_" & intLoop0 & "' name='txtAncMajorDefect_" & intLoop0 & "' " _
                                    & " value='" & Format(intVal1, "0") & IIf(intAQLFormula > 0, "/" & Format(intVal2, "0"), "") & "' " _
                                    & " readonly onclick='" & strUserSelectionAnchor & "' " _
                                    & " class='InputNoBorder AncHomePage' " _
                                    & " style='width: 100%;text-align:center;cursor:pointer;background-color:transparent;" & IIf(intAQLFormula > 0 AndAlso intVal1 > intVal2, "color:#ef5518", "") & "' />")
                                Response.Write("<input type='hidden' id='hdItemMajorDefect_" & intLoop0 & "' name='hdItemMajorDefect_" & intLoop0 & "' value='" & intVal1 & "' />")
                                Response.Write("<input type='hidden' id='hdItemMajorDefectsAllowed_" & intLoop0 & "' name='hdItemMajorDefectsAllowed_" & intLoop0 & "' value='" & intVal2 & "' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            ' Minor Defects
                            Response.Write("<td align='right' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow' >")
                            If intLoop1 < 1 Then
                                intVal1 = Val(dtItemHdr.Rows(intLoop).Item("MinorDefect"))
                                intVal2 = Val(dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed"))
                                Response.Write("<input type='text' id='txtAncMinorDefect_" & intLoop0 & "' name='txtAncMinorDefect_" & intLoop0 & "' " _
                                    & " value='" & Format(intVal1, "0") & IIf(intAQLFormula > 0, "/" & Format(intVal2, "0"), "") & "' " _
                                    & " readonly onclick='" & strUserSelectionAnchor & "' " _
                                    & " class='InputNoBorder AncHomePage' " _
                                    & " style='width: 100%;text-align:center;cursor:pointer;background-color:transparent;" & IIf(intAQLFormula > 0 AndAlso intVal1 > intVal2, "Color:#ef5518", "") & "' />")
                                Response.Write("<input type='hidden' id='hdItemMinorDefect_" & intLoop0 & "' name='hdItemMinorDefect_" & intLoop0 & "' value='" & intVal1 & "' />")
                                Response.Write("<input type='hidden' id='hdItemMinorDefectsAllowed_" & intLoop0 & "' name='hdItemMinorDefectsAllowed_" & intLoop0 & "' value='" & intVal2 & "' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                            ' -------------------------------------------------------------

                            ' ------------- Result ----------------------------------------
                            Response.Write("<td align='center' valign='middle' class='BorderRightSilver " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                strValue = Trim(dtItemHdr.Rows(intLoop).Item("WorkmanShip_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_WorkManShip"), "@@@@", "0100")
                                Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                            ' -------------------------------------------------------------
                        End If
                    End If

                    If (blnApplicablility = False) Then '=================BY VIJAY ==============================

                        If blnShowCartons Then
                            ' ------------- Cartons ---------------------------------------
                            'dblCartonPack = 0
                            'If Val(dtItemHdr.Rows(intLoop).Item("AcceptedQty")) > 0 AndAlso Val(dtItemHdr.Rows(intLoop).Item("POMstPackQty")) > 0 Then
                            '    If Val(dtItemHdr.Rows(intLoop).Item("POMstPackQty")) <> 0 Then
                            '        dblCartonPack = Val(dtItemHdr.Rows(intLoop).Item("AcceptedQty")) / Val(dtItemHdr.Rows(intLoop).Item("POMstPackQty"))
                            '        If dblCartonPack <> Math.Floor(dblCartonPack) Then
                            '            dblCartonPack = Math.Floor(dblCartonPack) + 1
                            '        Else : dblCartonPack = Math.Floor(dblCartonPack)
                            '        End If
                            '    End If
                            'End If

                            ' Cartons Packed 2
                            If intInspectionMode > 1 Then
                                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop'>")
                                Response.Write("<input type='text' id='txtCartonsPacked2_" & intLoop & "' name='txtCartonsPacked2_" & intLoop & "' " _
                                    & " class='InputNoBorder questext2' " & IIf(intMode > 0, " onchange='OnChangeCartonsPacked2(" & intLoop0 & ", 0)' ", "readonly") & " " _
                                    & " value='" & Format(dtItemHdr.Rows(intLoop).Item("CartonsPacked2"), "##0.##") & "' style='width:100%; text-align:right;' />")
                                Response.Write("</td>")
                            End If

                            ' Cartons Packed
                            Response.Write("<td align='right' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & IIf(intMode > 0 AndAlso intInspectionMode < 2, "", " yellow") & "'>")
                            AvailableCartonManualFeeding = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~97")) > 0
                            If intLoop1 < 1 Then
                                dblVal = Val(dtItemHdr.Rows(intLoop).Item("CartonsPacked"))

                                If AvailableCartonManualFeeding = False Then
                                    If dblVal < 1 AndAlso Trim(dtItemHdr.Rows(intLoop).Item("SampleRqstHdrlRowID")) <> "" AndAlso dtItemHdr.Rows(intLoop).Item("MstPackQty") <> 0 Then
                                        dblVal = Val(Val(dtItemHdr.Rows(intLoop).Item("OrderQty")) / Val(dtItemHdr.Rows(intLoop).Item("MstPackQty")))
                                    End If
                                End If
                                Response.Write("<input type='text' id='txtCartonsPacked_" & intLoop0 & "' name='txtCartonsPacked_" & intLoop0 & "' " _
                                    & " class='InputNoBorder questext2' " & IIf(intMode > 0 AndAlso intInspectionMode < 2, " onchange='CalculateCartonTotal(3)' ", "readonly") & " " _
                                    & " value='" & Format(dblVal, "##0.##") & "' style='width: 100%;text-align:right; background-color: transparent;' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            ' To Inspect Cartons
                            If int2InspectCartons <> 9 Then
                                Response.Write("<td align='right' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow' >")
                                If intLoop1 < 1 Then
                                    Response.Write("<input type='text' id='txtToInspectCartons_" & intLoop0 & "' name='txtToInspectCartons_" & intLoop0 & "' " _
                                        & " class='InputNoBorder questext2 yellow' readonly " _
                                        & " value='" & Val(dtItemHdr.Rows(intLoop).Item("AllowedCartonInspection")) & "' style='width: 100%;text-align:right;' />")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' Cartons Inspected
                            Response.Write("<td align='right' valign='middle' class='BorderRightSilver " & IIf(intLoop1 < 1, "BorderTop", "") & "' >")
                            If intLoop1 < 1 Then
                                Response.Write("<input type='text' id='txtCartonsInspected_" & intLoop0 & "' name='txtCartonsInspected_" & intLoop0 & "' " _
                                    & " class='InputNoBorder questext2' " _
                                    & " " & IIf(intMode > 0 AndAlso (dtHdr.Rows(0).Item("AutoFillCarton") = 0 OrElse int2InspectCartons = 9), "", "readonly") & " " _
                                    & " onchange='CalculateCartonTotal(4)' " _
                                    & " value='" & dtItemHdr.Rows(intLoop).Item("CartonsInspected") & "' " _
                                    & " style='width: 100%;text-align:right;" & IIf(dtItemHdr.Rows(intLoop).Item("AllowedCartonInspection") > dtItemHdr.Rows(intLoop).Item("CartonsInspected"), "Color:#ef5518", "") & "' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                            ' -------------------------------------------------------------
                        End If
                    End If

                    If (blnApplicablility = False) Then '=================BY VIJAY ==============================

                        ' ---------------Inspection Status ----------------------------
                        If intInspStatusColumn > 0 Then
                            ' PKG Appearance And Labeling
                            If blnPackagingAppearance Then
                                Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    strValue = Trim(dtItemHdr.Rows(intLoop).Item("PKG_App_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_PackagingAppearanceAndLabeling"), "@@@@", "1000")
                                    Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' PKG Measurement
                            If blnPackagingMeasurement Then
                                Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    strValue = Trim(dtItemHdr.Rows(intLoop).Item("PKG_Me_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_PackagingMeasurementWeightQuantity"), "@@@@", "1000")
                                    Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' Barcode
                            If blnBarcodes Then
                                Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    strValue = Trim(dtItemHdr.Rows(intLoop).Item("Barcode_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_Barcodes"), "@@@@", "1000")
                                    Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' Digital
                            If blnDigital Then
                                Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    intVal1 = Val(dtItemHdr.Rows(intLoop).Item("Digital_Count")) : strValue = IIf(intVal1 > 0, Format(intVal1, "##0"), "-nil-")

                                    'If intVal1 > 0 Then
                                    '    strValue2 = "javascript:ShowImages(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("QRPOItemHdrID") & "" & Chr(34) & ")"
                                    'Else
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_Digitals"), "@@@@", "0001")
                                    'End If
                                    Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                                    If intVal1 > 0 Then Response.Write(" <a title='Show Images' class='AncHomePage' href='javascript:ShowImages(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("QRPOItemHdrID") & "" & Chr(34) & ")'><img height='16' width='16' src='../sysImages/Digitals.gif' /></a>")

                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' Enclosure
                            If blnEnclosure Then
                                Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    strValue = Trim(dtItemHdr.Rows(intLoop).Item("EnclCount")) : If Trim(strValue) = "" Then strValue = "-none-"
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_Enclosure"), "@@@@", "1000")
                                    Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' POTnA Test Reports
                            If intPOTestReportMode < 5 Then
                                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    If Val(dtItemHdr.Rows(intLoop).Item("TestReportStatus")) = 1 Then
                                        strValue = "Pending" : strValue2 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus)
                                    ElseIf Val(dtItemHdr.Rows(intLoop).Item("TestReportStatus")) = 2 Then
                                        strValue = "Expired" : strValue2 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AlertIcon)
                                    ElseIf Val(dtItemHdr.Rows(intLoop).Item("TestReportStatus")) = 3 Then
                                        strValue = "Valid" : strValue2 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)
                                    Else : strValue = "" : strValue2 = ""
                                    End If
                                    If Trim(strValue) <> "" Then
                                        Response.Write("<img alt='" & Trim(strValue) & "' src='" & Trim(strValue2) & "' />")
                                        strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_TestReport"), "@@@@", "1000")
                                        Response.Write("&nbsp;<a href='" & strValue2 & "' class='questions'>")
                                    End If
                                    Response.Write("" & strValue & "</a>")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' On-Site Test
                            If blnOnSiteTest Then
                                Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    strValue = Trim(dtItemHdr.Rows(intLoop).Item("OnSiteTest_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_On_Site"), "@@@@", "1000")
                                    Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' Sample Purpose
                            If blnSamplePurpose Then
                                Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    intVal1 = Val(dtItemHdr.Rows(intLoop).Item("SamplePurpose_Count")) : strValue = IIf(intVal1 > 0, Format(intVal1, "##0"), "-nil-")
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_SamplePurpose"), "@@@@", "1000")
                                    Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' Item Measurement
                            If blnItemMeasurement Then
                                Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    strValue = Trim(dtItemHdr.Rows(intLoop).Item("ItemMeasurement_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_ItemMeasurement"), "@@@@", "1000")
                                    Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' More Parameter
                            If intMoreParamFormat > 0 Then
                                Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    strValue = FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.EditIcon)
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_MoreParameters"), "@@@@", "0010")
                                    Response.Write("<img src='" & strValue & "' title='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158") & "' alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158") & "' " & _
                                       " style='cursor: pointer' onclick='" & strValue2 & "' />")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If

                            ' Overall
                            If blnOverAllInspection Then
                                Response.Write("<td align='center' valign='middle' class='BorderRightSilver " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                                If intLoop1 < 1 Then
                                    strValue = Trim(dtItemHdr.Rows(intLoop).Item("Overall_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                    strValue2 = Replace(strUserSelectionAnchor, "@@@@", "1000")
                                    Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If
                        End If
                    End If
                    'Added By Vivek Singh 07-Nov-2015
                    If blnHologram Then
                        'If CommonFxn.DateCheck.GetDatesDifference(dtItemHdr.Rows(intLoop).Item("Hologram_Expirydt"), DateTime.Now) > 0 Then
                        Response.Write("<td align='center' valign='middle' class='BorderRightSilver " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'><a class='questions' " & IIf(CommonFxn.DateCheck.GetDatesDifference(dtItemHdr.Rows(intLoop).Item("Hologram_Expirydt"), DateTime.Now) > 0, " style='color:red' ", "") & "  href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) & Chr(34) & ")'>" & Trim(dtItemHdr.Rows(intLoop).Item("HologramNo")) & " </a></td> ")
                        'Else
                        'Response.Write("<td align='center' valign='middle' class='BorderRightSilver " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'><a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) & Chr(34) & ")'>" & Trim(dtItemHdr.Rows(intLoop).Item("HologramNo")) & " </a></td> ")
                        'End If

                    End If




                    ' Fabric Inspection ----By Vijay 08/05/2015
                    If (blnApplicablility) Then '=================BY VIJAY ==============================
                        Response.Write("<td align='center' colspan='2' valign='middle' class='BorderRightSilver " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                        If intLoop1 < 1 Then
                            strValue = Trim(dtItemHdr.Rows(intLoop).Item("Overall_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                            strValue2 = Replace(strUserSelectionAnchor, "@@@@", "1000")
                            Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If

                    If blnAddNew Then
                        Response.Write("<td align='center' valign='middle' class='BorderRightSilver " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                        If intLoop1 < 1 Then
                            Response.Write("<a href='javascript:OpenPOItemHelp(" & Chr(34) & strQRPOItemHdrID & Chr(34) & ")' class='questions'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01") & "</a>")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If

                    ' End If
                    ' -------------------------------------------------------------
                    Response.Write("</tr>")

                    If blnSizeBreakUP OrElse blnShipToBreakUP Then
                        Response.Write("<tr id='trSzRow_" & Trim(strPODtlRowID) & "_" & intLoop & "' style='display:none' >")
                        Response.Write("<td width='1%' align='left' valign='top' class='BorderLeftSilver BorderRight lightsilver'>&nbsp;</td>")
                        Response.Write("<td colspan='" & (8 + IIf(intInspectionMode > 3, 1, 0) + IIf(intInspectionMode = 1, 0, 2)) & "' align='left' valign='top' class='BorderTop BorderRight lightsilver'>&nbsp;</td>")

                        Response.Write("<td nowrap colspan='" & (8 + IIf(blnWorkmanship, 4 + IIf(intInspectionMode < 4, 3, 0), 0) + IIf(blnShowCartons, 2 + IIf(intInspectionMode > 1, 1, 0) + IIf(int2InspectCartons <> 9, 1, 0), 0)) & "' align='right' valign='top' class='BorderTop'>")
                        If blnSizeBreakUP AndAlso blnShipToBreakUP Then
                            DisplayPOItemShipToSizeDetails(Trim(dtHdr.Rows(0).Item("ActivityID")), Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")), Trim(strPODtlRowID), Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")), dtHdr.Rows(0).Item("AutoFillAcceptedQty"), intLoop)
                        ElseIf blnSizeBreakUP AndAlso Not blnShipToBreakUP Then
                            DisplayPOItemSizeDetails(Trim(dtHdr.Rows(0).Item("ActivityID")), Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")), Trim(strPODtlRowID), Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), dtHdr.Rows(0).Item("AutoFillAcceptedQty"), intLoop)
                        ElseIf Not blnSizeBreakUP AndAlso blnShipToBreakUP Then
                            DisplayPOItemShipToDetails(Trim(dtHdr.Rows(0).Item("ActivityID")), Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")), Trim(strPODtlRowID), Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), dtHdr.Rows(0).Item("AutoFillAcceptedQty"), intLoop)
                        End If
                        Response.Write("</td>")
                        If intInspStatusColumn > 0 OrElse blnAddNew Then
                            Response.Write("<td colspan='" & (intInspStatusColumn + IIf(blnAddNew, 1, 0)) & "' align='left' valign='top' class='BorderTop BorderRightSilver lightsilver'>&nbsp;</td>")
                        End If
                        Response.Write("</tr>")
                    End If
                    strLastPONo = strPONo : strLastItem = strItem : strLastItemDs = strItemDs : strLastColor = strColor : strLastBaseMatID = strBaseMatID
                    intLoop += 1 : intLoop1 += 1
                Loop
                intLoop0 += 1
            End While
            ' ===================================================================================================

            Response.Write(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            Response.Write(" var iQRItemDtlCount = " & intLoop & ", iQRItemHdrCount = " & intLoop0 & "; " & vbNewLine)
            Response.Write(" </script>" & vbNewLine)

            ' ---- Footer -------------------------------------------------
            If dtItemHdr.Rows.Count > 0 Then
                Response.Write("<tr>")
                Response.Write("<td colspan='" & (12 + IIf(intInspectionMode > 3, 1, 0) + IIf(intInspectionMode = 1, 0, 2)) & "' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~106") & ":&nbsp;&nbsp;&nbsp;</td>")
                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                Response.Write("<input type='text' id='txtTotalAvailableQty' name='txtTotalAvailableQty' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AvailableQty"), "0.####") & "' style='width:100%;text-align:right' />")
                Response.Write("<input type='hidden' id='txtTotalAvailableQty2' name='txtTotalAvailableQty2' value='" & Format(dtHdr.Rows(0).Item("AvailableQty"), "0.####") & "' />")
                Response.Write("</td>")

                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                Response.Write("<input type='text' id='txtTotalAcceptedQty' name='txtTotalAcceptedQty' class='InputNoBorder silver questext2 XXSmall Bold' readonly value='" & Format(dtHdr.Rows(0).Item("AcceptedQty"), "0.####") & "' style='width:100%;text-align:right' />")
                Response.Write("</td>")
                Response.Write("<td class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                Response.Write("<input type='text' id='txtTotalShortStockQty' name='txtTotalShortStockQty' readonly class='InputNoBorder silver questext2 XXSmall Bold' " & _
                                " value='" & Format(dtHdr.Rows(0).Item("ShortStockQty"), "0.####") & "' style='width:100%;text-align:right' />")
                Response.Write("</td>")
                Response.Write("<td class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
                If (blnApplicablility = False) Then '=================BY VIJAY ==============================
                    If blnWorkmanship Then
                        If intInspectionMode < 4 Then
                            ' ------------- Inspect Qty -----------------------------------
                            Response.Write("<td width='1%' class='silver Bold XXSmall' align='right' valign='middle' >")
                            Response.Write("<input type='text' id='txtSampleSizeCodeDescr' name='txtSampleSizeCodeDescr' " _
                                & " readonly value='" & dtHdr.Rows(0).Item("SampleSizeDescr") & "' " _
                                & " class='InputNoBorder silver questext2 XXSmall Bold' " _
                                & " style='width:20px;text-align:center;" & IIf(intAQLFormula > 0, "visibility:hidden", "") & "' />")
                            Response.Write("<input type='hidden' id='hdSampleCodeID' name='hdSampleCodeID' value='" & dtHdr.Rows(0).Item("SampleCodeID") & "' />")
                            Response.Write("</td>")

                            Response.Write("<td width='1%' class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                            Response.Write("<input type='text' id='txtSampleSizeCodeQty' name='txtSampleSizeCodeQty' " _
                                & " readonly  value='" & Format(dtHdr.Rows(0).Item("AllowedInspectionQty"), "0.####") & "' " _
                                & " class='InputNoBorder silver questext2 XXSmall Bold' style='width:50px;text-align:right' />")    '' onChange='javascript:CalculateToInspectQty()' 
                            Response.Write("</td>")
                            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                            Response.Write("<input type='text' id='txtTotalInspectedQty' name='txtTotalInspectedQty' " _
                                & " readonly  value='" & Format(dtHdr.Rows(0).Item("InspectedQty"), "0.####") & "' " _
                                & " class='InputNoBorder silver questext2 XXSmall Bold' style='width:100%;text-align:right' />")
                            Response.Write("</td>")
                        End If
                        ' -------------------------------------------------------------

                        ' ------------- Defects ---------------------------------------
                        Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                        Response.Write("<input type='text' id='txtTotalCritical' name='txtTotalCritical' " _
                            & " readonly  value='" & Format(dtHdr.Rows(0).Item("CriticalDefect"), "0") & "' " _
                            & " class='InputNoBorder silver questext2 XXSmall Bold' " _
                            & " style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed"), "Color:#ef5518;", "") & IIf(intAQLFormula > 0, "visibility:hidden;", "") & "' />")
                        Response.Write("</td>")

                        Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                        Response.Write("<input type='text' id='txtTotalMajor' name='txtTotalMajor' " _
                            & " readonly  value='" & Format(dtHdr.Rows(0).Item("MajorDefect"), "0") & "' " _
                            & " class='InputNoBorder silver questext2 XXSmall Bold' " _
                            & " style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed"), "Color:#ef5518;", "") & IIf(intAQLFormula > 0, "visibility:hidden;", "") & "' />")
                        Response.Write("</td>")

                        Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                        Response.Write("<input type='text' id='txtTotalMinor' name='txtTotalMinor' " _
                            & " readonly  value='" & Format(dtHdr.Rows(0).Item("MinorDefect"), "0") & "' " _
                            & " class='InputNoBorder silver questext2 XXSmall Bold' " _
                            & " style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed"), "Color:#ef5518;", "") & IIf(intAQLFormula > 0, "visibility:hidden;", "") & "' />")
                        Response.Write("</td>")
                        ' -------------------------------------------------------------

                        ' --------------- Result --------------------------------------
                        Response.Write("<td class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
                        ' -------------------------------------------------------------
                    End If
                End If
                If (blnApplicablility = False) Then '=================BY VIJAY ==============================

                    If blnShowCartons Then
                        ' ------------- Cartons ---------------------------------------
                        Response.Write("<td colspan='" & IIf(intInspectionMode > 1, 2, 1) & "' class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle'>")
                        Response.Write("<input type='text' id='txtTotalCartonsPacked' name='txtTotalCartonsPacked' class='InputNoBorder silver questext2 XXSmall Bold' " & IIf(intMode > 0, " onchange='checkInteger(this,0)' ", " readOnly ") & " value='" & Format(dtHdr.Rows(0).Item("CartonsPacked"), "0") & "' style='width:100%;text-align:right' />")
                        Response.Write("</td>")

                        If int2InspectCartons <> 9 Then
                            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle'>")
                            Response.Write("<input type='text' id='txtTotalToInspectCartons' name='txtTotalToInspectCartons' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AllowedCartonInspection"), "0") & "' style='width:100%;text-align:right' />")
                            Response.Write("</td>")
                        End If

                        Response.Write("<td class='silver BorderRightSilver Bold XXSmall' align='right' valign='middle'>")
                        Response.Write("<input type='text' id='txtTotalInspectedCartons' name='txtTotalInspectedCartons' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("CartonsInspected"), "0") & "' style='width:100%;text-align:right' />")
                        Response.Write("</td>")
                        ' -------------------------------------------------------------
                    End If
                End If
                If intInspStatusColumn > 0 OrElse blnAddNew Then
                    Dim cols As Int16 = 0
                    cols = cols + IIf(blnPackagingAppearance, 1, 0) + IIf(blnPackagingMeasurement, 1, 0) + IIf(blnBarcodes, 1, 0)

                    If cols > 0 Then
                        Response.Write("<td colspan = '" & cols & "' class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
                    End If

                    If blnDigital Then
                        Response.Write("<td class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;<a title='Show Images' class='AncHomePage' href='javascript:ShowImages()'>" & dtDigitals.Rows.Count & IIf(dtDigitals.Rows.Count > 0, " <img height='16' width='16' src='../sysImages/Digitals.gif'/> ", "") & "</a></td>")
                    End If

                    Response.Write("<td colspan = '" & ((intInspStatusColumn - cols - (IIf(blnDigital, 1, 0))) + IIf(blnAddNew, 1, 0) + IIf((blnApplicablility), 2, 0) + IIf(blnHologram, 1, 0)) & "' class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>") '=================BY VIJAY ==============================
                End If
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------

            ' ------------- Legends ---------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  colspan='" & intTotalColumn + IIf((blnApplicablility), -8, 0) & "' nowrap align='left' class='BorderTopSilver questext2'>") '=================BY VIJAY ==============================

            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage) & ";&nbsp;")

            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage) & ";&nbsp;")
            If IsPOApprovalEnabled Then
                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage) & ";&nbsp;")
            End If
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage) & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage) & ";&nbsp;")

            Response.Write("<input type='hidden' id='hdShipToList' name='hdShipToList' value='" & GetShipToList() & "'/>")
            Response.Write("<input type='button' id='btnSaveShipToList' name='btnSaveShipToList' value='' style='width:0px; height:0px; display:none;' onclick='javascript:CopyPOQtyNow()' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------
            Response.Write("</table>")
        End Sub

        Private Sub DisplayPOItemSizeDetails(ByVal strActID As String, ByVal strPOItemHdrRowID As String, ByVal strPOItemDtlRowID As String, ByVal strQRPODtlRowID As String, ByVal intAutoFillAcceptedQty As Integer, ByVal intRow As Integer)
            Dim intSzLoop As Integer
            Dim strSql, strPODtlRowID As String
            Dim dtPOSzDtl As DataTable
            Dim dblAvailQty, dblAcceptQty, dblShortStockQty As Double
            strPODtlRowID = Trim(dtItemHdr.Rows(intRow).Item("PODtlRowID"))
            ' -- Load Data -----------------------------------------------------
            strSql = " Select POSz.ItemSizeID as SizeID, gdSz.SizeGroupDescr, " & _
                " Sum(gdHdrSz.OrderQty * POItemDtl.QtySet) As OrderQty, " & _
                " ISNULL((Select SUM(Case " & _
                " 			When QRHdr.Status in ('00','10') Then POHSz.OrderQty " & _
                " 			When QRHdr.Status in ('40','45','50') Then QRSz.AcceptedQty " & _
                " 		Else QRSz.AvailableQty End) As EarlierInspected " & _
                " 	From QRPOItemSizeDtl QRSz " & _
                " 	INNER JOIN QRPOItemDtl QRDtl on QRDtl.pRowID = QRSz.QRPOItemDtlID " & _
                " 	INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID " & _
                " 	        And QRHdr.ActivityID = '" & strActID & "' " & _
                "           And QRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	INNER JOIN POItemDtl PODtl on PODtl.pRowID = QRDtl.POItemDtlRowID " & _
                " 	INNER JOIN POItemHdrSizeDtl POHSz on POHSz.POItemHdrID = PODtl.POItemHdrID And POHSz.SizeID = QRSz.SizeID " & _
                " 	Where QRDtl.POItemDtlRowID = '" & strPOItemDtlRowID & "' " & _
                " 	        And QRDtl.pRowID <> '" & strQRPODtlRowID & "' " & _
                " 	        And QRSz.SizeID = POSz.ItemSizeID),0) As EarlierInspected, " & _
                " 0 As AvailableQty, 0 as AcceptedQty, 0 as ShortStockQty " & _
                " From POItemDtlSizeDtl POSz " & _
                " INNER JOIN POItemDtl POItemDtl On POItemDtl.pRowID = POSz.POItemDtlID " & _
                " INNER JOIN GenSizeGroupMst gdSz On gdSz.pRowID = POSz.ItemSizeID " & _
                " INNER JOIN POItemHdrSizeDtl gdHdrSz On gdHdrSz.POItemHdrID = POSz.POItemHdrID " & _
                " 		And gdHdrSz.SizeID = POSz.SetSizeID " & _
                " Where POSz.POItemHdrID = '" & strPOItemHdrRowID & "' " & _
                "           And POSz.POItemDtlID = '" & strPOItemDtlRowID & "' " & _
                " Group by POSz.ItemSizeID, gdSz.SizeGroupDescr "
            DataSet = CommonFxn.GetData(strSql)
            dtPOSzDtl = DataSet.Tables(0)
            ' ------------------------------------------------------------------

            ' -- Putting Heading -----------------------------------------------
            dblAvailQty = FrontObject.ComputeDataTable(dtSize, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' ")
            dblAcceptQty = FrontObject.ComputeDataTable(dtSize, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' ")

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%'nowrap valign='middle' align='center' class='silver bold BorderLeftSilver BorderTopSilver BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intRow & ", 0)'>x</a>")
            Response.Write("<input type='hidden' id='hdShipCount_" & strPOItemDtlRowID & "_" & intRow & "' name='hdShipCount_" & strPOItemDtlRowID & "_" & intRow & "' value='0' />")
            Response.Write("<input type='hidden' id='hdSizeCount_" & strPOItemDtlRowID & "_" & intRow & "' name='hdSizeCount_" & strPOItemDtlRowID & "_" & intRow & "' value='" & dtPOSzDtl.Rows.Count & "' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~127"), " ", "<br/>") & "&nbsp;</td>") ' Size
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~120"), " ", "<br/>") & "&nbsp;</td>") ' Order
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528"), " ", "<br/>") & "&nbsp;</td>") ' Inspected-TD
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122"), " ", "<br/>") & "&nbsp;") ' Available
            Response.Write("<br/><input type='text' id='txtHdrSzAvailableQty_" & strPOItemDtlRowID & "_" & intRow & "' name='txtHdrSzAvailableQty_" & strPOItemDtlRowID & "_" & intRow & "' " & _
                " " & IIf(intMode > 0, " ", " readonly ") & " " & _
                " value='" & dblAvailQty & "' " & _
                " onchange='FillSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", 0)' " & _
                " style='width:100%; text-align:Right;' class='InputNoBorder XXSmall questext2' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123"), " ", "<br/>") & "&nbsp;") ' Accepted
            Response.Write("<br/><input type='text' id='txtHdrSzAcceptedQty_" & strPOItemDtlRowID & "_" & intRow & "' name='txtHdrSzAcceptedQty_" & strPOItemDtlRowID & "_" & intRow & "' " & _
                " " & IIf(intMode > 0, " ", " readonly ") & " " & _
                " value='" & dblAcceptQty & "' " & _
                " onchange='FillSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", 1)' " & _
                " style='width:100%; text-align:Right;' class='InputNoBorder XXSmall questext2' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightSilver'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~125"), " ", "<br/>") & "&nbsp;</td>") ' Short Stock Qty
            Response.Write("<td width='93%' valign='middle' align='left' class='lightsilver XXSmall Bold'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Putting Data --------------------------------------------------
            For intSzLoop = 0 To dtPOSzDtl.Rows.Count - 1

                dblAvailQty = FrontObject.ComputeDataTable(dtSize, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And SizeID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")
                dblAcceptQty = FrontObject.ComputeDataTable(dtSize, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And SizeID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")
                dblShortStockQty = FrontObject.ComputeDataTable(dtSize, "Sum(ShortStockQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                                    " And SizeID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")

                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderLeftSilver BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("&nbsp;" & (intSzLoop + 1) & ".&nbsp;")
                Response.Write("<input id='hdSzSizeID_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " & _
                        " name='hdSzSizeID_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " & _
                        " type='hidden' value='" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' onfocus='alert(this.id)' />")
                Response.Write("<input id='hdSzShipToID_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " & _
                        " name='hdSzShipToID_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' type='hidden' value='' />")
                Response.Write("&nbsp;</td>")

                ' Size Descr
                Response.Write("<td width='1%' align='left' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeGroupDescr")) & "</td>")

                ' Order Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("<input id='txtSzOrderQty_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " & _
                        " name='txtSzOrderQty_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " & _
                        " type='text' value='" & Format(dtPOSzDtl.Rows(intSzLoop).Item("OrderQty"), "##0") & "' readonly class='InputNoBorder questext2 XXSmall' " & _
                        " style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                ' Inspected Earlier
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("<input id='txtSzInspEarlier_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' name='txtSzInspEarlier_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " & _
                        " type='text' value='" & Format(dtPOSzDtl.Rows(intSzLoop).Item("EarlierInspected"), "##0") & "' readonly " & _
                        " class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                ' Available  Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtSzAvailableQty_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " _
                        & " name='txtSzAvailableQty_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " _
                        & " value='" & Format(dblAvailQty, "##0") & "' " _
                        & " " & IIf(intMode > 0, " ", " readonly ") & " " _
                        & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", 0, " & intSzLoop & ", 0)' " _
                        & " style='width:100%; text-align:Right; " _
                        & " " & IIf(dblAvailQty > dtPOSzDtl.Rows(intSzLoop).Item("OrderQty") - dtPOSzDtl.Rows(intSzLoop).Item("EarlierInspected"), "color:Red;", "") & "' " _
                        & " class='InputNoBorder XXSmall questext2' TabIndex='" & (10 + intSzLoop) & "'/>")
                Response.Write("</td>")

                ' Accepted  Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtSzAcceptedQty_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " _
                        & " name='txtSzAcceptedQty_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " _
                        & " value='" & Format(IIf(intAutoFillAcceptedQty = 0, dblAcceptQty, dblAvailQty), "##0") & "' " _
                        & " " & IIf(intMode > 0 And intAutoFillAcceptedQty = 0, "", " readonly ") & " " _
                        & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", 0, " & intSzLoop & ", 1)' " _
                        & " style='width:100%; text-align:Right; " _
                        & " " & IIf(intAutoFillAcceptedQty = 0 And dblAvailQty > dblAvailQty, "color:Red;", "") & "' " _
                        & " class='InputNoBorder XXSmall questext2' TabIndex='" & (10 + intSzLoop) & "'/>")
                Response.Write("</td>")

                ' Short Stock Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRightSilver BorderBottom questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtSzShortStockQty_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " _
                        & " name='txtSzShortStockQty_" & strPOItemDtlRowID & "_" & intRow & "_0_" & intSzLoop & "' " _
                        & " value='" & Format(dblShortStockQty, "##0") & "' " & IIf(intMode > 0, "", " readonly ") & " " _
                        & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", 0, " & intSzLoop & ", 2)' " _
                        & " style='width:100%; text-align:Right;' class='InputNoBorder XXSmall questext2' TabIndex='" & (10 + intSzLoop) & "'/>")
                Response.Write("</td>")
                Response.Write("<td width='93%' valign='top' align='left' class='lightsilver questext2'>&nbsp;</td>")

                Response.Write("</tr>")
            Next
            ' ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='7%' colspan='7' class='lightsilver BorderTopSilver FourPX'>&nbsp;</td>")
            Response.Write("<td width='93%' colspan='1' class='lightsilver FourPX'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Sub DisplayPOItemShipToDetails(ByVal strActID As String, ByVal strPOItemHdrRowID As String, ByVal strPOItemDtlRowID As String, ByVal strQRPODtlRowID As String, ByVal intAutoFillAcceptedQty As Integer, ByVal intRow As Integer)
            Dim intShpLoop As Integer
            Dim strSql, strPODtlRowID As String
            Dim dtPOSzDtl As DataTable
            Dim dblAvailQty, dblAcceptQty, dblShortStockQty As Double
            strPODtlRowID = Trim(dtItemHdr.Rows(intRow).Item("PODtlRowID"))
            ' -- Load Data -----------------------------------------------------
            strSql = " Select POShp.ShipToID, gdShp.ShipToSeq, ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End), " & _
                " (POShp.OrderQty * POItemDtl.QtySet) As OrderQty, " & _
                " ISNULL((Select SUM(Case When QRHdr.Status in ('00', '10') Then POHShp.OrderQty " & _
                " 			When QRHdr.Status in ('40','45','50') Then QRShp.AcceptedQty " & _
                " 			Else QRShp.AvailableQty End) As EarlierInspected " & _
                " 	From QRPOItemShipToDtl QRShp " & _
                " 	INNER JOIN QRPOItemDtl QRDtl on QRDtl.pRowID = QRShp.QRPOItemDtlID " & _
                " 	INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID And QRHdr.ActivityID = '" & strActID & "' " & _
                "                   And QRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	INNER JOIN POItemDtl PODtl on PODtl.pRowID = QRDtl.POItemDtlRowID " & _
                " 	INNER JOIN POItemHdrShipToDtl POHShp on POHShp.POItemHdrID = PODtl.POItemHdrID And POHShp.ShipToID = QRShp.ShipToID " & _
                " 	Where QRDtl.POItemDtlRowID = POItemDtl.pRowID And QRDtl.pRowID <> '" & strQRPODtlRowID & "' " & _
                " 		And QRShp.ShipToID = POShp.ShipToID),0) As EarlierInspected, " & _
                " 0 As AvailableQty, 0 as AcceptedQty, 0 as ShortStockQty " & _
                " From POItemHdrShipToDtl POShp " & _
                " INNER JOIN POItemDtl POItemDtl On POItemDtl.pRowID = '" & strPOItemDtlRowID & "' And POItemDtl.POItemHdrID = POShp.POItemHdrID " & _
                " INNER JOIN AssoAddress gdShp On gdShp.pRowID = POShp.ShipToID " & _
                " Where POShp.POItemHdrID = '" & strPOItemHdrRowID & "' "
            If Not blnShowAllPorts Then
                strSql = " Select t.ShipToID, t.ShipToSeq, t.ShipToDescr, t.OrderQty, t.EarlierInspected, t.AvailableQty, t.AcceptedQty " & _
                    " From (" & strSql & ") t " & _
                    " Where ((t.EarlierInspected < t.OrderQty) Or (t.AvailableQty+t.AcceptedQty > 0)) "
            End If
            strSql &= " Order by ShipToSeq, ShipToID "
            DataSet = CommonFxn.GetData(strSql)
            dtPOSzDtl = DataSet.Tables(0)
            ' ------------------------------------------------------------------

            ' -- Putting Heading -----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold XXSmall BorderLeftSilver BorderTopSilver BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intRow & ", 0)'>x</a>")
            Response.Write("<input type='hidden' id='hdShipCount_" & strPOItemDtlRowID & "_" & intRow & "' name='hdShipCount_" & strPOItemDtlRowID & "_" & intRow & "' value='" & dtPOSzDtl.Rows.Count & "' />")
            Response.Write("<input type='hidden' id='hdSizeCount_" & strPOItemDtlRowID & "_" & intRow & "' name='hdSizeCount_" & strPOItemDtlRowID & "_" & intRow & "' value='0' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~128"), " ", "<br/>") & "&nbsp;</td>") 'Ship To
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~120"), " ", "<br/>") & "&nbsp;</td>") ' Order
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528"), " ", "<br/>") & "&nbsp;</td>") ' Inspected-TD
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122"), " ", "<br/>") & "&nbsp;</td>") ' Available
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123"), " ", "<br/>") & "&nbsp;</td>") ' Accepted
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightSilver'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~125"), " ", "<br/>") & "&nbsp;</td>") ' Short Stock Qty
            Response.Write("<td width='93%' valign='middle' align='left' class='lightsilver XXSmall Bold'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Putting Data --------------------------------------------------
            For intShpLoop = 0 To dtPOSzDtl.Rows.Count - 1

                dblAvailQty = FrontObject.ComputeDataTable(dtShipTo, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And ShipToID = '" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) & "' ")
                dblAcceptQty = FrontObject.ComputeDataTable(dtShipTo, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And ShipToID = '" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) & "' ")
                dblShortStockQty = FrontObject.ComputeDataTable(dtShipTo, "Sum(ShortStockQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And ShipToID = '" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) & "' ")
                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderLeftSilver BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("&nbsp;" & (intShpLoop + 1) & ".&nbsp;")
                Response.Write("<input id='hdSzShipToID_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " & _
                               " name='hdSzShipToID_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " & _
                               " type='hidden' value='" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) & "' />")
                Response.Write("<input id='hdSzSizeID_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0'  " & _
                               "name='hdSzSizeID_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0'  " & _
                               "type='hidden' value='' />")
                Response.Write("&nbsp;</td>")

                ' Ship To Descr
                Response.Write("<td width='1%' align='left' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToDescr")) & "</td>")

                ' Order Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("<input id='txtSzOrderQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " & _
                               " name='txtSzOrderQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " & _
                               " type='text' value='" & Format(dtPOSzDtl.Rows(intShpLoop).Item("OrderQty"), "##0") & "' readonly " & _
                               " class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                ' Inspected Earlier
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("<input id='txtSzInspEarlier_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " & _
                               " name='txtSzInspEarlier_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " & _
                               " type='text' value='" & Format(dtPOSzDtl.Rows(intShpLoop).Item("EarlierInspected"), "##0") & "' " & _
                               " readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                ' Available  Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtSzAvailableQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " _
                    & " name='txtSzAvailableQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " _
                    & " value='" & Format(dblAvailQty, "##0") & "' " _
                    & " " & IIf(intMode > 0, " ", " readonly ") & " " _
                    & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", " & intShpLoop & ", 0, 0)' " _
                    & " style='width:100%; text-align:Right; " _
                    & " " & IIf(dblAvailQty > dtPOSzDtl.Rows(intShpLoop).Item("OrderQty") - dtPOSzDtl.Rows(intShpLoop).Item("EarlierInspected"), "color:Red;", "") & "' " _
                    & " class='InputNoBorder XXSmall questext2' TabIndex='" & (10 + intShpLoop) & "'/>")
                Response.Write("</td>")

                ' Accepted  Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtSzAcceptedQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " _
                    & "name='txtSzAcceptedQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " _
                    & " value='" & Format(IIf(intAutoFillAcceptedQty = 0, dblAcceptQty, dblAvailQty), "##0") & "' " _
                    & " " & IIf(intMode > 0 And intAutoFillAcceptedQty = 0, "", " readonly ") & " " _
                    & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", " & intShpLoop & ", 0, 1)' " _
                    & " style='width:100%; text-align:Right; " _
                    & " " & IIf(intAutoFillAcceptedQty = 0 And dblAvailQty > dblAvailQty, "color:Red;", "") & "' " _
                    & " class='InputNoBorder XXSmall questext2' TabIndex='" & (10 + intShpLoop) & "'/>")
                Response.Write("</td>")

                ' Short Stock Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRightSilver BorderBottom questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtSzShortStockQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " _
                        & " name='txtSzShortStockQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_0' " _
                        & " value='" & Format(dblShortStockQty, "##0") & "' " & IIf(intMode > 0, "", " readonly ") & " " _
                        & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", " & intShpLoop & ", 0, 2)' " _
                        & " style='width:100%; text-align:Right;' class='InputNoBorder XXSmall questext2' TabIndex='" & (10 + intShpLoop) & "'/>")
                Response.Write("</td>")

                Response.Write("<td width='93%' valign='top' align='left' class='lightsilver questext2'>&nbsp;</td>")
                Response.Write("</tr>")
                AddShipTo2DataTable(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID"), dtPOSzDtl.Rows(intShpLoop).Item("ShipToDescr"), dtPOSzDtl.Rows(intShpLoop).Item("ShipToSeq"), IIf(dblAvailQty > 0, 1, 0))
            Next
            ' ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='7%' colspan='7' class='lightsilver BorderTopSilver FourPX'>&nbsp;</td>")
            Response.Write("<td width='93%' colspan='1' class='lightsilver FourPX'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Sub DisplayPOItemShipToSizeDetails(ByVal strActID As String, ByVal strPOItemHdrRowID As String, ByVal strPOItemDtlRowID As String, ByVal strQRPODtlRowID As String, ByVal strSzGrpID As String, ByVal intAutoFillAcceptedQty As Integer, ByVal intRow As Integer)
            Dim intShpLoop, intSzLoop, intSr As Integer
            Dim strSql, strShipToID, strPODtlRowID As String
            Dim dtPOSzDtl, dtSz As DataTable
            Dim dblOrderQty, dblInspectedQty, dblAvailQty, dblAcceptQty, dblRowAvailQty, dblShortStockQty As Double
            strPODtlRowID = Trim(dtItemHdr.Rows(intRow).Item("PODtlRowID"))
            ' -- Load Data -----------------------------------------------------
            strSql = " Select POShpSz.ShipToID, gdShp.ShipToSeq, ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End), " & _
                " POSz.ItemSizeID as SizeID, gdSz.SizeGroupDescr,  POShpSz.OrderQty * POItemDtl.QtySet As OrderQty, " & _
                " ISNULL((Select SUM(Case When QRHdr.Status in ('00','10') Then POHShpSz.OrderQty " & _
                " 			When QRHdr.Status in ('40','45','50') Then QRShpSz.AcceptedQty " & _
                " 			Else QRShpSz.AvailableQty End) As EarlierInspected " & _
                " 	From QRPOItemShipToSizeDtl QRShpSz " & _
                " 	INNER JOIN QRPOItemDtl QRDtl on QRDtl.pRowID = QRShpSz.QRPOItemDtlID " & _
                " 	INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID And QRHdr.ActivityID = '" & strActID & "' " & _
                "                   And QRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	INNER JOIN POItemDtl PODtl on PODtl.pRowID = QRDtl.POItemDtlRowID " & _
                " 	INNER JOIN POItemHdrShipToSizeDtl POHShpSz on POHShpSz.POItemHdrID = PODtl.POItemHdrID And POHShpSz.ShipToID = QRShpSz.ShipToID And POHShpSz.SizeID = QRShpSz.SizeID " & _
                " 	Where QRDtl.POItemDtlRowID = POItemDtl.pRowID And QRDtl.pRowID <> '" & strQRPODtlRowID & "' " & _
                " 		And QRShpSz.ShipToID = POShpSz.ShipToID And QRShpSz.SizeID = POShpSz.SizeID),0) As EarlierInspected, " & _
                " 0 As AvailableQty, 0 as AcceptedQty, 0 as ShortStockQty " & _
                " From POItemHdrShipToSizeDtl POShpSz " & _
                " INNER JOIN POItemDtl POItemDtl On POItemDtl.pRowID = '" & strPOItemDtlRowID & "' And POItemDtl.POItemHdrID = POShpSz.POItemHdrID " & _
                " INNER JOIN POItemDtlSizeDtl POSz On POSz.POItemHdrID = POShpSz.POItemHdrID And POSz.POItemDtlID = POItemDtl.pRowID And POSz.SetSizeID = POShpSz.SizeID " & _
                " INNER JOIN AssoAddress gdShp On gdShp.pRowID = POShpSz.ShipToID " & _
                " INNER JOIN GenSizeGroupMst gdSz On gdSz.pRowID = POSz.ItemSizeID " & _
                " Where POShpSz.POItemHdrID = '" & strPOItemHdrRowID & "' "
            If Not blnShowAllPorts Then
                strSql = " Select t.ShipToID, t.ShipToSeq, t.ShipToDescr, t.SizeID, t.SizeGroupDescr, " & _
                    " t.OrderQty, t.EarlierInspected, t.AvailableQty, 0 as AcceptedQty " & _
                    " From (" & strSql & ") t " & _
                    " Where ((t.EarlierInspected < t.OrderQty) Or (t.AvailableQty+t.AcceptedQty > 0)) "
            End If
            strSql &= " Order by ShipToSeq, ShipToID, SizeID "
            strSql &= "     " & Chr(253) & "        " & _
                " Select pRowID As SizeID, SizeGroupDescr From GenSizeGroupMst Where GenRowID = '" & strSzGrpID & "' Order by SeqNo "
            DataSet = CommonFxn.GetData(strSql)
            dtPOSzDtl = DataSet.Tables(0)
            dtSz = DataSet.Tables(1)
            ' ------------------------------------------------------------------

            ' -- Putting Heading -----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' rowspan='2' nowrap valign='middle' align='center' class='silver XXSmall Bold XXSmall BorderLeftSilver BorderTopSilver BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intRow & ", 0)'>x</a>")
            Response.Write("<input type='hidden' id='hdShipCount_" & strPOItemDtlRowID & "_" & intRow & "' name='hdShipCount_" & strPOItemDtlRowID & "_" & intRow & "' value='" & dtPOSzDtl.Rows.Count & "' />")
            Response.Write("<input type='hidden' id='hdSizeCount_" & strPOItemDtlRowID & "_" & intRow & "' name='hdSizeCount_" & strPOItemDtlRowID & "_" & intRow & "' value='" & dtSz.Rows.Count & "' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' rowspan='2' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~128"), " ", "<br/>") & "</td>") 'Ship To
            For intSzLoop = 0 To dtSz.Rows.Count - 1
                Response.Write("<td width='5%' colspan='5' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver " & IIf(intSzLoop < dtSz.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & "'>")
                Response.Write("" & Trim(dtSz.Rows(intSzLoop).Item("SizeGroupDescr")) & "</td>")
            Next
            Response.Write("<td rowspan='2' nowrap valign='middle' align='center' class='lightsilver XXSmall Bold'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            For intSzLoop = 0 To dtSz.Rows.Count - 1
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~120"), " ", "<br/>") & "&nbsp;</td>") ' Order
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528"), " ", "<br/>") & "&nbsp;</td>") ' Inspected-TD
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122"), " ", "<br/>") & "&nbsp;</td>") ' Available
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite BorderRightWhite'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123"), " ", "<br/>") & "&nbsp;</td>") ' Accepted
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite " & IIf(intSzLoop < dtSz.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & "'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~125"), " ", "<br/>") & "&nbsp;</td>") ' Short Stock Qty
            Next
            Response.Write("</tr>")
            '' ------------------------------------------------------------------

            ' -- Putting Data --------------------------------------------------
            intShpLoop = 0 : intSr = 0
            While intShpLoop < dtPOSzDtl.Rows.Count
                strShipToID = Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID"))
                intSr += 1

                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderLeftSilver BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("&nbsp;" & intSr & ".&nbsp;")
                Response.Write("&nbsp;</td>")

                ' Ship To Descr
                Response.Write("<td width='1%' align='left' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToDescr")) & "</td>")

                dblRowAvailQty = 0
                For intSzLoop = 0 To dtSz.Rows.Count - 1
                    dblOrderQty = FrontObject.ComputeDataTable(dtPOSzDtl, "Sum(OrderQty)", _
                        " ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblInspectedQty = FrontObject.ComputeDataTable(dtPOSzDtl, "Sum(EarlierInspected)", _
                        " ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblAvailQty = FrontObject.ComputeDataTable(dtShipToSize, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                        " And ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblAcceptQty = FrontObject.ComputeDataTable(dtShipToSize, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                        " And ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblShortStockQty = FrontObject.ComputeDataTable(dtShipToSize, "Sum(ShortStockQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                                          " And ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblRowAvailQty += dblAvailQty

                    ' Order Qty
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                    Response.Write("<input id='txtSzOrderQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " & _
                                   " name='txtSzOrderQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " & _
                                   " type='text' value='" & Format(dblOrderQty, "##0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                    Response.Write("<input id='hdSzSizeID_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' name='hdSzSizeID_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "'  " & _
                                   " type='hidden' value='" & dtSz.Rows(intSzLoop).Item("SizeID") & "' />")
                    Response.Write("<input id='hdSzShipToID_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' name='hdSzShipToID_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "'  " & _
                                   " type='hidden' value='" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) & "' />")
                    Response.Write("</td>")

                    ' Inspected Earlier
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                    Response.Write("<input id='txtSzInspEarlier_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " & _
                                   " name='txtSzInspEarlier_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " & _
                                   " type='text' value='" & Format(dblInspectedQty, "##0") & "' readonly class='InputNoBorder questext2 XXSmall' " & _
                                   " style='width:100%; text-align:Right; background-color: transparent' />")
                    Response.Write("</td>")

                    ' Available  Qty
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                    Response.Write("<input type='text' id='txtSzAvailableQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " _
                        & " name='txtSzAvailableQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " _
                        & " value='" & Format(dblAvailQty, "##0") & "' " & IIf(intMode > 0, " ", " readonly ") & " " _
                        & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", " & intShpLoop & ", " & intSzLoop & ", 0)' " _
                        & " style='width:100%; text-align:Right; " _
                        & " " & IIf(dblAvailQty > dblOrderQty - dblInspectedQty, "color:Red;", "") & "' " _
                        & " class='InputNoBorder XXSmall questext2' TabIndex='" & (10 + intShpLoop) & "'/>")
                    Response.Write("</td>")

                    ' Accepted  Qty
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                    Response.Write("<input type='text' id='txtSzAcceptedQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " _
                        & " name='txtSzAcceptedQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " _
                        & " value='" & Format(IIf(intAutoFillAcceptedQty = 0, dblAcceptQty, dblAvailQty), "##0") & "' " _
                        & " " & IIf(intMode > 0 And intAutoFillAcceptedQty = 0, "", " readonly ") & " " _
                        & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", " & intShpLoop & ", " & intSzLoop & ", 1)' " _
                        & " style='width:100%; text-align:Right; " _
                        & " " & IIf(intAutoFillAcceptedQty = 0 And dblAvailQty > dblAvailQty, "color:Red;", "") & "' " _
                        & " class='InputNoBorder XXSmall questext2' TabIndex='" & (10 + intShpLoop) & "'/>")
                    Response.Write("</td>")

                    ' Short Stock Qty
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='" & IIf(intSzLoop < dtSz.Rows.Count - 1, "BorderRight", "BorderRightSilver") & " BorderBottom questext2 XXSmall'>")
                    Response.Write("<input type='text' id='txtSzShortStockQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " _
                        & " name='txtSzShortStockQty_" & strPOItemDtlRowID & "_" & intRow & "_" & intShpLoop & "_" & intSzLoop & "' " _
                        & " value='" & Format(dblShortStockQty, "##0") & "' " & IIf(intMode > 0, " ", " readonly ") & " " _
                        & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intRow & ", " & intShpLoop & ", " & intSzLoop & ", 2)' " _
                        & " style='width:100%; text-align:Right;' class='InputNoBorder XXSmall questext2' TabIndex='" & (10 + intShpLoop) & "'/>")
                    Response.Write("</td>")
                Next
                Response.Write("<td nowrap valign='middle' align='center' class='lightsilver XXSmall Bold'>&nbsp;</td>")
                Response.Write("</tr>")
                AddShipTo2DataTable(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID"), dtPOSzDtl.Rows(intShpLoop).Item("ShipToDescr"), dtPOSzDtl.Rows(intShpLoop).Item("ShipToSeq"), IIf(dblRowAvailQty > 0, 1, 0))

                Do While intShpLoop < dtPOSzDtl.Rows.Count
                    If strShipToID <> Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) Then Exit Do
                    intShpLoop += 1
                Loop

            End While
            ' ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='" & (2 + (5 * dtSz.Rows.Count)) & "' class='lightsilver BorderTopSilver FourPX'>&nbsp;</td>")
            Response.Write("<td class='lightsilver FourPX'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Sub AddShipTo2DataTable(ByVal strShipToID As String, ByVal strShipToDs As String, ByVal intShipToSeq As Integer, ByVal intIsSelected As Int16)
            Dim dr(), dRow As DataRow

            dr = dtShipToList.Select("ShipToID = '" & strShipToID & "' ")
            If dr.Length > 0 Then
                If dr(0).Item("IsSelected") < 1 Then dr(0).Item("IsSelected") = intIsSelected
                Exit Sub
            End If

            dRow = dtShipToList.NewRow()
            dRow.Item("ShipToID") = strShipToID
            dRow.Item("ShipToDs") = strShipToDs
            dRow.Item("ShipToSeq") = intShipToSeq
            dRow.Item("IsSelected") = intIsSelected
            dtShipToList.Rows.Add(dRow)
        End Sub

        Public Function GetShipToList() As String
            If dtShipToList.Rows.Count < 1 Then Return ""

            Dim intShpLoop As Integer
            Dim drShip() As DataRow
            Dim strShipToList As String

            drShip = dtShipToList.Select("1=1", "ShipToSeq")

            strShipToList = ""
            For intShpLoop = 0 To drShip.Length - 1
                strShipToList &= IIf(intShpLoop = 0, "", "|") & drShip(intShpLoop).Item("ShipToDs") _
                    & "~" & drShip(intShpLoop).Item("ShipToID") _
                    & "~" & Format(drShip(intShpLoop).Item("IsSelected"), "0")
            Next
            Return strShipToList
        End Function
#End Region

#Region " Inspection Report Comments "
        Public Sub DisplayInspectionReportComments()
            If Trim(dtHdr.Rows(0).Item("pRowId")) = "" Then Exit Sub
            If dtQRComment.Rows.Count < 1 And intMode < 1 Then Exit Sub

            Dim strValue As String

            ' ========= Inspection Report Comments ===========================================================
            strValue = "ShowHideID(GetObjectByID(" & Chr(34) & "btnInspectionReportEntryComments_AddComments" & Chr(34) & "), ##SHOW##)"
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'  onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")

            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' colspan='4' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='QRComments' class='questext2 Bold SmallCaps' href='#Top'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~11") & "</a>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver'>&nbsp;")
            '' Response.Write("<input type='hidden' id='hdInspectionReportEntryComments_Save' name='hdInspectionReportEntryComments_Save' value='' />")
            If intMode > 0 Then
                Response.Write("<input id='btnInspectionReportEntryComments_AddComments' name='btnInspectionReportEntryComments_AddComments' class='InputTopButton AncHomePage' type='button' " _
                    & " style='visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & "' " _
                    & " value='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01") & "' onclick=javascript:InspectionReportEntryComments_AddComments(2) />")
            End If
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver'>&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver' colspan='6'>")
            Response.Write("<table id='InspectionReportEntryComments_Table' name='InspectionReportEntryComments_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
            ' ========= End - Inspection Report Comments =====================================================        
        End Sub
#End Region

#Region " Quality Parameters "
        Public Sub DisplayQualityParameters()
            Dim strValue As String

            Response.Write("<br/>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td width = '98%' nowrap align='left' colspan='4' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='QRParameters' class='questions Bold SmallCaps'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~12") & "</a>") ' Quality Parameters
            Response.Write("&nbsp;</td>")
            Response.Write("<td width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("<a href ='javascript:jsCallMasterForm(" & Chr(34) & "GEN_NAV" & Chr(34) & "," & Chr(34) & "555" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' class ='AncHomePage'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~40") & "</a>&nbsp;</td>") 'Definition
            Response.Write("<td width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            strValue = QRParamFxn.DisplayQRParamDetails()
            If Trim(strValue) <> "" Then
                Response.Write("<tr height='24'>")
                Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver'>")
                Response.Write(strValue & "</td></tr>")
            End If
            Response.Write("</table>")
        End Sub
#End Region

#Region " Production Status "
        Public Sub DisplayProductionStatus()
            If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~94") = 7 Then Exit Sub
            Dim strValue As String

            Response.Write("<br/>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td width = '98%' nowrap align='left' colspan='4' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='anchProductionStatus' class='questions Bold SmallCaps'>&nbsp;Productoin Status</a>") ' Production Status
            Response.Write("&nbsp;</td>")
            Response.Write("<td width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("<a href ='javascript:jsCallMasterForm(" & Chr(34) & "GEN_NAV" & Chr(34) & "," & Chr(34) & "594" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' class ='AncHomePage'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~40") & "</a>&nbsp;</td>") 'Definition
            Response.Write("<td width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            ' Completion Date
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap align='left' width='1%' valign='middle' class='BorderLeftSilver BorderTopSilver BorderBottomSilver questext2'>&nbsp;Est. Completion Date&nbsp;</td>")
            Response.Write("<td colspan='3' width='49%' align='left' class='BorderLeftSilver BorderTopSilver BorderBottomSilver questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtProductionStatusDate", "hdProductionStatusDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ProductionCompletionDt")), , intMode > 0 And blnModifyInspectionDt, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
            Response.Write("</td>")
            Response.Write("<td nowrap align='right' width='50%' colspan='2' valign='middle' class='BorderRightSilver BorderTopSilver BorderBottomSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            strValue = QRProductinStatusFxn.DisplayQRProductionStatusDetails()
            If Trim(strValue) <> "" Then

                Response.Write("<tr height='24'>")
                Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver BorderBottomSilver'>")
                Response.Write(strValue & "</td></tr>")
            End If
            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr height='22'>")
            Response.Write("<td colspan='6' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
            Response.Write("&nbsp;Remarks&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr height='22'>")
            Response.Write("<td colspan='6' align='left' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;&nbsp;")
            Response.Write("<textarea id='txtPStatus_Remark' name='txtPStatus_Remark' class='InputBorder questext2' style='width:96%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtHdr.Rows(0).Item("ProductionStatusRemark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("</table>")
        End Sub
#End Region

#Region " Vendor Acceptance "
        Public Sub DisplayVendorAcceptance()
            'If Trim(dtHdr.Rows(0).Item("pRowID")) = "" OrElse intVendorAcceptance < 1 OrElse (Val(strQRStatus) <> 20 AndAlso Val(strQRStatus) < 40) Then Exit Sub
            If Trim(dtHdr.Rows(0).Item("pRowID")) = "" OrElse intVendorAcceptance < 0 OrElse (Val(strQRStatus) <> 20 AndAlso Val(strQRStatus) < 40) Then Exit Sub
            Dim sValue As String
            Dim bIntimation, bAcceptance As Boolean

            iIntimationExpireDuration = Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration"))
            blnCanAccept = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")

            ' -- Heading -------------------------------------------------------
            bIntimation = Not IsDBNull(dtHdr.Rows(0).Item("VendorAcceptanceIntimation"))
            bAcceptance = Not IsDBNull(dtHdr.Rows(0).Item("VendorAcceptanceOn"))
            ' ------------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' -- Heading -------------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' colspan='5' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='QRComments' class='questext2 Bold SmallCaps' href='#Top'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~13") & "</a>&nbsp;</td>") 'Vendor's Acceptance
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver'>&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Intimation ----------------------------------------------------
            If bIntimation Then
                sValue = Format(dtHdr.Rows(0).Item("VendorAcceptanceIntimation"), "dd-MMM-yyyy h:mm tt")
            Else : sValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~22")  ' Pending"
            End If
            Response.Write("<tr height='24px'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~20") & "&nbsp;</td>") ' Intimation
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2'>&nbsp;&nbsp;&nbsp;&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~21") & "&nbsp;</td>") ' Sent On
            Response.Write("<td nowrap width='28%' align='left' valign='middle' class='BorderRight BorderTopSilver " & IIf(bIntimation, "questext2", "ErrorMessage") & " Bold'>")
            Response.Write("" & sValue & "&nbsp;</td>")

            Response.Write("<td nowrap colspan='2' width='69%' align='left' valign='middle' class='BorderTopSilver questext2'>&nbsp;&nbsp;</td>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
            If CommonFxn.User.ContactType = 0 AndAlso Not bAcceptance Then
                Response.Write("<input type='button' name='btnVendorAcceptanceIntimation' id='btnVendorAcceptanceIntimation' " _
                    & " value=' " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(bIntimation, "24", "23")) & " ...  ' onclick='javascript:SendIntimation2Vendor()' " _
                    & " class='InputButtonBorder XXSmall' style='width: 160px; height: 20px; margin: 2px;' />")
            ElseIf CommonFxn.User.ContactType = 2 Then
                Response.Write("<input type='button' name='btnVendorAcceptanceShowPrompt' id='btnVendorAcceptanceShowPrompt' " _
                    & " value='  " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~43") & " ...  ' onclick='javascript:ShowVendorAcceptancePrompt()' " _
                    & " class='InputButtonBorder XXSmall' style='width: 160px; height: 20px; margin: 2px;' />")
            End If
            Response.Write("&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Acceptance ----------------------------------------------------
            If bIntimation And intVendorAcceptance > 5 Then
                If bAcceptance Then
                    sValue = "<span class='questext2 Bold'>" & Format(dtHdr.Rows(0).Item("VendorAcceptanceOn"), "dd-MMM-yyyy h:mm tt") & "</span>"
                ElseIf iIntimationExpireDuration > 0 AndAlso Val(dtHdr.Rows(0).Item("VendorAcceptanceIntimationHours")) > iIntimationExpireDuration Then
                    sValue = "<span class='ErrorMessage Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~25") & " " & Format(Val(dtHdr.Rows(0).Item("VendorAcceptanceIntimationHours")) - iIntimationExpireDuration, "##0") & " (Hr).</span>"
                Else : sValue = "<span class='questext2'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~22") & "</span>"
                End If
                Response.Write("<tr height='24px'>")
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~26") & "&nbsp;</td>") ' Acceptance
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2'>&nbsp;&nbsp;&nbsp;&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~27") & "&nbsp;</td>") ' Accepted On
                Response.Write("<td nowrap width='28%' align='left' valign='middle' class='BorderRight BorderTopSilver'>")
                Response.Write("" & sValue & "&nbsp;</td>")

                Response.Write("<td nowrap colspan='2' width='69%' align='center' valign='middle' class='BorderTopSilver questext2'>&nbsp;")
                If bAcceptance AndAlso Trim(dtHdr.Rows(0).Item("VendorAcceptanceHostAddress")) <> "" Then Response.Write("@&nbsp;" & Trim(dtHdr.Rows(0).Item("VendorAcceptanceHostAddress")) & "")
                Response.Write("&nbsp;</td>")

                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                If Not bAcceptance And blnCanAccept Then
                    Response.Write("<input type='button' name='btnVendorAcceptanceOn' id='btnVendorAcceptanceOn' " _
                        & " value='  " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~28") & " ' onclick='javascript:SaveVendorAcceptance()' " _
                        & " class='InputButtonBorder XXSmall' style='width: 160px; height: 20px; margin: 2px;' />")
                End If
                Response.Write("&nbsp;&nbsp;&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' ------------------------------------------------------------------

            ' -- Accepted By ---------------------------------------------------
            If bIntimation AndAlso intVendorAcceptance > 5 AndAlso bAcceptance Then
                sValue = Trim(dtHdr.Rows(0).Item("VendorAppectanceByUser"))
                If Trim(sValue) <> "" Then
                    sValue = "<span class='ErrorMessage Bold'>" & sValue & "</span>"
                Else
                    sValue = Trim(dtHdr.Rows(0).Item("VendorAppectanceByName"))
                    If Trim(sValue) = "" Then sValue = Trim(dtHdr.Rows(0).Item("VendorAppectanceByEmail"))
                    sValue = "<span class=' questext2 Bold'>" & sValue & "</span>"
                End If
                sValue &= "<span class='questext2'> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~568") & " <b>" & Format(Val(dtHdr.Rows(0).Item("VendorAcceptanceIntimationHours")), "##0") & " (HH)</b> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~569") & ".</span>"

                Response.Write("<tr height='24px'>")
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~30") & "&nbsp;</td>")
                Response.Write("<td width='98%' colspan='4' align='left' valign='middle' class='BorderTopSilver'>&nbsp;&nbsp;&nbsp;&nbsp;" & sValue & "&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' ------------------------------------------------------------------

            ' -- Acceptance Comments -------------------------------------------
            If bIntimation And intVendorAcceptance > 5 Then
                sValue = Trim(dtHdr.Rows(0).Item("VendorAcceptanceComment"))
                If Trim(sValue) <> "" OrElse (Not bAcceptance And blnCanAccept) Then
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
                    Response.Write("<td colspan='5' width='99%' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                    If Not bAcceptance And blnCanAccept Then
                        Response.Write("<textarea id='txtVendorAcceptanceComment' name='txtVendorAcceptanceComment' rows='4' cols='50' class='InputNoBorder questext2' " _
                            & " style='width:96%' >" & Trim(sValue) & "</textarea>")
                    Else : Response.Write("<span class=' questext2 Bold'>" & sValue & "</span>")
                    End If
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If
            End If
            ' ------------------------------------------------------------------

            ' -- Bottom Gap ----------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='6' valign='top' class='BorderTopSilver FourPX'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            Response.Write("</table>")
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveVendorAcceptanceViaAjax(ByVal strQRHdrID As String, ByVal strVendorComments As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim strVendorHostAddress, strVal As String
            strVendorHostAddress = HttpContext.Current.Request.UserHostAddress

            ' -- Build User Details ---------------------------------------------
            strVal = ""
            If CommonFxn.User.ContactType < 1 Then
                strVal &= " VendorAppectanceByID = '" & CommonFxn.User.ID & "', VendorAppectanceByName = NULL, VendorAppectanceByEmail = NULL, "
            Else    '' If CommonFxn.User.ContactType = 2 Then
                strVal &= " VendorAppectanceByID = NULL, VendorAppectanceByName = '" & Replace(Trim(CommonFxn.User.Name), "'", "''") & "', VendorAppectanceByEmail = NULL, "
            End If
            ' -------------------------------------------------------------------

            ' -- Record Acceptance ----------------------------------------------
            strQry = " UPDATE QRFeedbackhdr SET " & _
                " VendorAcceptanceOn = getdate(), " & strVal & " " & _
                " VendorAcceptanceHostAddress = " & IIf(Trim(strVendorHostAddress) = "", "NULL", "'" & Replace(Trim(strVendorHostAddress), "'", "''") & "'") & ", " & _
                " VendorAcceptanceComment = " & IIf(strVendorComments = "", "NULL", "N'" & Replace(Trim(strVendorComments), "'", "''") & "'") & " " & _
                " From QRFeedbackhdr QRHdr " & _
                " Where QRHdr.pRowID = '" & Trim(strQRHdrID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~600")
            ' -------------------------------------------------------------------
            Return ""
        End Function
#End Region
#End Region

#Region " Client side Functions - called via AJAX "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetQRSampleSizeAndDefects(ByVal strInspLvlID As String, ByVal strQLMajorID As String, ByVal strQLMinorID As String, ByVal dblBatchSize As Double) As String
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            GetQRSampleSizeAndDefects = POFxn.GetQRSampleSizeAndDefects(strInspLvlID, dblBatchSize, strQLMajorID, strQLMinorID)
        End Function
#End Region

#Region " Save Data - called via AJAX "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function InspectionReportEntry_SaveViaAJAX(ByVal strpRowID As String, ByVal iAQLFormula As Integer, ByVal strInspectionDt As String, _
                ByVal sHeaderStr As String, ByVal sItemStr As String, ByVal sPOQAStatusStr As String, _
                ByVal strStatusStr As String, ByVal sQRParamStr As String, ByVal sCommentStr As String, ByVal strQRPOItemHdrIDNotToUpdate As String, _
                ByVal sQRPStatusStr As String) As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            QRParamFxn = New QRQualiltyParameter(CommonFxn)
            QRProductinStatusFxn = New QRProductionStatus(CommonFxn)
            intAQLFormula = iAQLFormula

            Dim strMsg, aVal() As String
            Dim iStatus, iOldStatus As Integer
            If Trim(strpRowID) = "" Then Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~632")

            ' -- Build Status Change -----------------------------------------------
            iStatus = -1 : iOldStatus = -1
            If Trim(strStatusStr) <> "" Then     '' Status; OldStatus
                aVal = Split(strStatusStr, "!~|")
                If aVal.Length < 10 Then ReDim Preserve aVal(9)
                iStatus = Val(aVal(0)) : iOldStatus = Val(aVal(1))
            End If
            ' ----------------------------------------------------------------------

            ' -- Save Data Tables to Database --------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~608")

            ' -- Save QRFeedBackHdr Details ----------------------------------------
            If Not Save_HeaderDetails(strpRowID, sHeaderStr, sPOQAStatusStr, iStatus) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~551")
            End If
            ' ----------------------------------------------------------------------

            ' -- Save Item Details -------------------------------------------------
            strMsg = Save_ItemDetails(strpRowID, sItemStr, iStatus, strInspectionDt, strQRPOItemHdrIDNotToUpdate)
            If Trim(strMsg) <> "" Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return strMsg
            End If
            ' ----------------------------------------------------------------------

            ' -- Save Comments -----------------------------------------------------
            If Not Save_Comments(strpRowID, sCommentStr) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~633")
            End If
            ' ----------------------------------------------------------------------

            ' -- Save UDP ----------------------------------------------------------
            If Not QRParamFxn.SaveQRParamDetails(strpRowID, sQRParamStr) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~634")
            End If
            ' ----------------------------------------------------------------------

            ' -- Save Production Status ----------------------------------------------------------
            If Not CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~94") = 7 Then
                If Not QRProductinStatusFxn.SaveQRProductionStatusDetails(strpRowID, sQRPStatusStr) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return "Could not save Production Status"
                End If
            End If
            ' ----------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            ' -- End Save Data Tables to Database ----------------------------------
            Return ""
        End Function

        Public Function Save_HeaderDetails(ByVal strpRowID As String, ByVal sSaveString As String, ByVal sSaveChangeReason As String, ByVal iStatus As Integer) As Boolean
            Dim sQry, arrHeader() As String
            sQry = ""

            ' -- Build Status Change -----------------------------------------------
            If iStatus >= 0 Then sQry &= " Status = '" & iStatus & "', "
            ' ----------------------------------------------------------------------

            ' -- Build PO QA Status Change -----------------------------------------
            If Trim(sSaveChangeReason) <> "" Then   '' POStatusDirty; POQAStatusID; POQAStatusDescr; POQAStatusChangeID; POQAStatusChangeDescr
                arrHeader = Split(sSaveChangeReason, "!~|")
                If arrHeader.Length < 10 Then ReDim Preserve arrHeader(9)
                If Val(arrHeader(0)) > 0 Then  '' If PO QA Status Changed
                    sQry &= " POQAStatusID = " & IIf(Trim(arrHeader(1)) = "", "Null", "'" & Trim(arrHeader(1)) & "'") & ", " & _
                        " POQAStatusChangeID = " & IIf(Trim(arrHeader(3)) = "", "Null", "'" & Trim(arrHeader(3)) & "'") & ", " & _
                        " POQAStatusChangeDescr = N'" & Replace(Trim(arrHeader(4)), "'", "''") & "', "

                    ' Maintain PO QA Status Change Log
                    If Not Save_POQAStatusLog(Trim(arrHeader(1)), Trim(arrHeader(2)), Trim(arrHeader(3)), Trim(arrHeader(4))) Then Return False
                End If
            End If
            ' ----------------------------------------------------------------------

            ' -- Build Header Query ------------------------------------------------
            If Trim(sSaveString) <> "" Then
                arrHeader = Split(sSaveString, "!~|")
                If arrHeader.Length < 100 Then ReDim Preserve arrHeader(99)

                ' Inspection Time           
                sQry &= " InspectionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(arrHeader(0)) & ", " & _
                        " ArrivalTime = " & IIf(Trim(arrHeader(1)) = "", "Null", "'" & Trim(arrHeader(1)) & "'") & ", " & _
                        " InspStartTime = " & IIf(Trim(arrHeader(2)) = "", "Null", "'" & Trim(arrHeader(2)) & "'") & ", " & _
                        " CompleteTime = " & IIf(Trim(arrHeader(3)) = "", "Null", "'" & Trim(arrHeader(3)) & "'") & ", "

                ' Team
                sQry &= " VendorAddress = " & IIf(Trim(arrHeader(4)) = "", "Null", "'" & Trim(arrHeader(4)) & "'") & ", " & _
                        " VendorContact = '" & Replace(Trim(arrHeader(5)), "'", "''") & "', " & _
                        " InspectorID = " & IIf(Trim(arrHeader(6)) = "", "Null", "'" & Trim(arrHeader(6)) & "'") & ", "

                ' Inspection Parameters
                sQry &= " AQLFormula = " & Val(arrHeader(10)) & ", " & _
                        " InspectionLevel = " & IIf(Trim(arrHeader(11)) = "", "Null", "'" & Trim(arrHeader(11)) & "'") & ", " & _
                        " QLMajor = " & IIf(Trim(arrHeader(12)) = "", "Null", "'" & Trim(arrHeader(12)) & "'") & ", " & _
                        " QLMinor = " & IIf(Trim(arrHeader(13)) = "", "Null", "'" & Trim(arrHeader(13)) & "'") & ", " & _
                        " TypeofInspection = " & IIf(Trim(arrHeader(14)) = "", "Null", "'" & Trim(arrHeader(14)) & "'") & ", " & _
                        " InspectionPlan = " & IIf(Trim(arrHeader(15)) = "", "Null", "'" & Trim(arrHeader(15)) & "'") & ", " & _
                        " SamplingPlan = " & IIf(Trim(arrHeader(16)) = "", "Null", "'" & Trim(arrHeader(16)) & "'") & ", "

                ' Quantity
                sQry &= " AutoFillAcceptedQty = " & Val(arrHeader(20)) & ", " & _
                        " AvailableQty = " & IIf(iStatus = 20, 0, Val(arrHeader(21))) & ", AcceptedQty = " & IIf(iStatus = 20, 0, Val(arrHeader(22))) & ", ShortStockQty = " & Val(arrHeader(23)) & ", "

                ' WorkmanShip
                sQry &= " AutoFillQty = " & Val(arrHeader(30)) & ", " & _
                        " SampleCodeID = " & IIf(Trim(arrHeader(32)) = "", "Null", "'" & Trim(arrHeader(32)) & "'") & ", " & _
                        " AllowedInspectionQty = " & Val(arrHeader(33)) & ", InspectedQty = " & Val(arrHeader(34)) & ", "

                ' Permissible Defects
                '' Save Always, though Applicable only at Report Level
                sQry &= " CritialDefectsAllowed = " & Val(arrHeader(41)) & ", MajorDefectsAllowed = " & Val(arrHeader(43)) & ", MinorDefectsAllowed = " & Val(arrHeader(45)) & ", "

                '' Defects Found - Not Editable in this Form
                '' sQry &= " CriticalDefect = " & Val(arrHeader(40)) & ", MajorDefect = " & Val(arrHeader(42)) & ", MinorDefect = " & Val(arrHeader(44)) & ", "

                ' Cartons
                sQry &= " AutoFillCarton = " & Val(arrHeader(50)) & ", " & _
                        " CartonsPacked = " & Val(arrHeader(51)) & ", " & _
                        " AllowedCartonInspection = " & Val(arrHeader(52)) & ", " & _
                        " CartonsInspected = " & Val(arrHeader(53)) & ", "

                ' Production Status
                sQry &= " ProductionCompletionDt = " & IIf(Trim(arrHeader(54)) = "", "ProductionCompletionDt", CommonFxn.DateCheck.GetStr2DateToSave(arrHeader(54))) & ", " & _
                        " ProductionStatusRemark = " & IIf(Trim(arrHeader(55)) = "", "ProductionStatusRemark", "'" & Replace(Trim(arrHeader(55)), "'", "''") & "'") & ", "
            End If
            ' ----------------------------------------------------------------------

            ' -- Finalize Query ----------------------------------------------------
            If Trim(sQry) = "" Then Return True
            sQry = " UPDATE QRFeedbackHdr SET " & sQry & " " & _
                " recDirty=1, recEnable=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(sQry, strpRowID, "Updation", "QRFeedbackHdr") < 0 Then Return False
            ' ----------------------------------------------------------------------

            Return True
        End Function

        Public Function Save_ItemDetails(ByVal strQRHdrID As String, ByVal sSaveString As String, ByVal iStatus As Integer, ByVal strInspectionDt As String, ByVal sQRPOItemHdrIDNotToUpdate As String) As String
            If Trim(strQRHdrID) = "" OrElse Trim(sSaveString) = "" Then Return ""

            Dim intUpdatePOTnA As Integer
            Dim arr(), arrRow(), sQryDtl, sQryHdr, strQRPOItemDtlID, strQRPOItemHdr, strLastQRPoItemHdr As String
            arr = Split(sSaveString, "|~!")

            ' 0~Do not Update|1~Always revise target date as per inspection planned|2~Revise target date, if planned earlier|3~Revise target date, if planned late
            intUpdatePOTnA = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.UpdatePOTnATarget, FrontCommon.InspectionActivityGroup.None)

            strQRPOItemDtlID = "" : strQRPOItemHdr = "" : strLastQRPoItemHdr = ""

            For intLoop = 0 To arr.Length - 1
                arrRow = Split(arr(intLoop), "!~|")
                If arrRow.Length < 60 Then ReDim Preserve arrRow(59)

                strQRPOItemDtlID = Trim(arrRow(0))
                strQRPOItemHdr = Trim(arrRow(1))

                If Trim(strQRPOItemDtlID) = "" OrElse Trim(strQRPOItemHdr) = "" Then Continue For

                If Val(arrRow(2)) < 1 Then      ' Delete
                    If Not POFxn.RemoveQualityReportItemDtl(Trim(strQRHdrID), Trim(strQRPOItemHdr), Trim(strQRPOItemDtlID)) Then Return "Could Not Delete Item"
                    strLastQRPoItemHdr = strQRPOItemHdr
                    Continue For
                End If

                sQryDtl = ""
                ' -- Save Into QRPOItemHdr Table --------------------------------------
                If Trim(strQRPOItemHdr) <> Trim(strLastQRPoItemHdr) Then
                    sQryHdr = ""

                    ' Workmanship
                    If intAQLFormula = 1 Then sQryHdr &= " SampleCodeID = " & IIf(Trim(arrRow(11)) = "", "null", "'" & Trim(arrRow(11)) & "'") & ", "
                    sQryHdr &= " AllowedInspectionQty = " & Val(arrRow(12)) & ",  InspectedQty = " & Val(arrRow(13)) & ", "

                    ' Permissible Defects
                    '' Save if Report or Row Level, though Applicable only at Item Level
                    If intAQLFormula < 2 Then
                        sQryHdr &= " CriticalDefectsAllowed = " & Val(arrRow(21)) & ", MajorDefectsAllowed = " & Val(arrRow(23)) & ", MinorDefectsAllowed = " & Val(arrRow(25)) & ", "
                    End If

                    ' Cartons
                    sQryHdr &= " CartonsPacked = " & Val(arrRow(30)) & ", " & _
                       " AllowedCartonInspection = " & Val(arrRow(31)) & ", " & _
                       " CartonsInspected = " & Val(arrRow(32)) & ", "

                    ' Update into QRPoItemDtl
                    sQryDtl &= sQryHdr

                    ' Overall Result
                    If iStatus = 20 Then
                        sQryHdr &= "Overall_InspectionResultID = NULL, "
                    End If

                    ' Finalize Query
                    sQryHdr = " UPDATE QRPOItemHdr SET " & sQryHdr & " " & _
                        " recEnable=1,recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " WHERE pRowID = '" & Trim(strQRPOItemHdr) & "' AND QRHdrID = '" & strQRHdrID & "' "
                    If CommonFxn.ExecuteQuery(sQryHdr) < 0 Then Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~601")
                End If
                ' ---------------------------------------------------------------------

                ' -- Save Quantity ----------------------------------------------------
                If Trim(strQRPOItemHdr) <> Trim(sQRPOItemHdrIDNotToUpdate) Then
                    sQryDtl &= " AvailableQty = " & IIf(iStatus = 20, 0, Val(arrRow(3))) & ", " & _
                        " AcceptedQty =" & IIf(iStatus = 20, "0", " Case When ISNULL(result.numVal1,0) > 0 Then 0 Else " & Val(arrRow(4)) & " End") & "," & _
                        " FurtherInspectionReqd = " & Val(arrRow(6)) & ", " & _
                        " ShortStockQty = " & Val(arrRow(7)) & ", " & _
                        " CartonsPacked2 = " & Val(arrRow(33)) & ", "
                End If
                ' ---------------------------------------------------------------------

                ' -- Save Into QRPOItemDtl Table --------------------------------------
                sQryDtl = " UPDATE QRPOItemDtl SET  " & sQryDtl & " " & _
                    " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " From QRPOItemDtl dtl" & _
                    " Inner Join QRPOItemHdr hdr On hdr.pRowID = dtl.QRPOItemHdrID " & _
                    " Left Join GenMst result On result.pGenRowID = hdr.Overall_InspectionResultID And result.GenID = '530' " & _
                    " Where dtl.pRowID = '" & strQRPOItemDtlID & "' AND dtl.QRHdrID = '" & strQRHdrID & "' "
                If CommonFxn.ExecuteQuery(sQryDtl) < 0 Then Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~602")
                ' ---------------------------------------------------------------------

                ' -- Update PO TnA Target Date ----------------------------------------
                If iStatus = 10 OrElse iStatus = 30 Then
                    If Not UpdatePOTnATarget(intUpdatePOTnA, Trim(arrRow(45)), Trim(arrRow(46)), Trim(arrRow(47)), strInspectionDt) Then
                        Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~603")
                    End If
                End If
                ' ---------------------------------------------------------------------

                ' -- Save Break Up Details --------------------------------------------
                If Trim(strQRPOItemHdr) = Trim(sQRPOItemHdrIDNotToUpdate) OrElse (Val(arrRow(41)) + Val(arrRow(42))) < 1 OrElse Trim(arrRow(40)) = "" Then Continue For
                If Val(arrRow(41)) > 0 AndAlso Val(arrRow(42)) > 0 Then
                    If Not SaveShipToSizeDetails(strQRPOItemDtlID, Trim(arrRow(40))) Then Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~604")
                ElseIf Val(arrRow(41)) > 0 AndAlso Val(arrRow(42)) = 0 Then
                    If Not SaveSizeDetails(strQRPOItemDtlID, Trim(arrRow(40))) Then Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~605")
                ElseIf Val(arrRow(41)) = 0 AndAlso Val(arrRow(42)) > 0 Then
                    If Not SaveShipToDetails(strQRPOItemDtlID, Trim(arrRow(40))) Then Return DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~606")
                End If
                ' ---------------------------------------------------------------------

                strLastQRPoItemHdr = strQRPOItemHdr
            Next

            Return ""
        End Function

        Private Function Save_POQAStatusLog(ByVal sPOQAStatusID As String, ByVal sPOQAStatusDescr As String, ByVal sPOQAStatusChangeID As String, ByVal sPOQAStatusChangeDescr As String) As Boolean
            Dim sSQL, strLogRowID As String
            If Trim(sPOQAStatusDescr) = "" Then Return True

            If Trim(sPOQAStatusChangeID) <> "" Then
                sPOQAStatusChangeDescr = FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(sPOQAStatusChangeID) & "'", "MainDescr")
            End If
            If Trim(sPOQAStatusChangeDescr) = "" Then Return True

            strLogRowID = CommonFxn.GenerateNewID("POQAStatusHistory")
            sSQL = " Insert into POQAStatusHistory (pRowID, LocID, InspectionID, StatusDs, ReasonDs, " & _
                " Type, recDirty, recEnable, recUser, recAddDt, recDt ) " & _
                " values ('" & strLogRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Trim(strpRowID) & "', " & _
                " N'" & Replace(Trim(sPOQAStatusDescr), "'", "''") & "', " & _
                " N'" & Replace(Trim(sPOQAStatusChangeDescr), "'", "''") & "', " & _
                " '21', 1, 1, '" & CommonFxn.User.ID & "', getDate(), getdate())"
            If CommonFxn.ExecuteQuery(sSQL) < 0 Then Return False
            Return True
        End Function

        Private Function Save_Comments(ByVal strQRHdrID As String, ByVal sSaveString As String) As Boolean
            Dim iLoop As Integer
            Dim strNewID, arr(), arrRow() As String
            If Trim(strQRHdrID) = "" OrElse Trim(sSaveString) = "" Then Return True

            arr = Split(sSaveString, "|~!")
            If IsNothing(arr) Then Return True

            For iLoop = 0 To arr.Length - 1
                arrRow = Split(arr(iLoop), "!~|")
                If arrRow.Length < 3 Then ReDim Preserve arrRow(2)
                strNewID = Trim(arrRow(0))                                                                           ' 0~pRowID|1~Comments|2~RemoveFlag

                If Trim(strNewID) = "" OrElse Trim(strNewID).Length < 10 Then
                    If Trim(arrRow(1)) <> "" And Val(arrRow(2)) = 0 Then                                                ' Insert
                        strNewID = CommonFxn.GenerateNewID("QRFeedbackComments")
                        strQry = "INSERT INTO QRFeedbackComments ( pRowID, LocID, QRHdrID, " & _
                            " Comments, recAddUser, recDirty, recEnable, recUser) " & _
                            " VALUES ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strQRHdrID) & "', " & _
                            " N'" & Replace(Trim(arrRow(1)), "'", "''") & "', " & _
                            " '" & CommonFxn.User.ID & "', 1, 1, '" & CommonFxn.User.ID & "')"
                    End If
                Else
                    If Trim(arrRow(1)) <> "" And Val(arrRow(2)) = 0 Then                                                ' Update
                        strQry = "UPDATE QRFeedbackComments SET " & _
                            " Comments = N'" & Replace(Trim(arrRow(1)), "'", "''") & "', " & _
                            " recDt=getDate(), recEnable=1, recDirty=1, recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & strNewID & "' And QRHdrID = '" & Trim(strQRHdrID) & "' "
                    Else
                        strQry = "Delete QRFeedbackComments " & _
                                 " Where pRowID='" & strNewID & "' And QRHdrID = '" & Trim(strQRHdrID) & "'"         ' Delete
                    End If
                End If

                If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) Then Return False
            Next

            Return True
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function InspectionReportEntry_GetDeviationModeViaAJAX(ByVal strpRowID As String, ByVal strOptionID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            Dim sQry, sRtn As String

            Dim dsTemp As DataSet
            sRtn = ""
            sQry = "-1" : If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024") Then sQry &= ",9"
            sQry = " SELECT ISNULL(MIN(qParam.numVal),0) As DeviationMode FROM QRPOItemMoreParamDtl_Save qParam " & _
                "       INNER JOIN QRPOItemHdr qItem on qItem.pRowID = qParam.QRPOItemHdrID " & _
                "       WHERE qParam.numVal in (" & sQry & ") AND qItem.QRHdrID = '" & Trim(strpRowID) & "' "
            dsTemp = CommonFxn.GetData(sQry)
            If Not IsNothing(dsTemp) AndAlso dsTemp.Tables.Count > 0 AndAlso dsTemp.Tables(0).Rows.Count > 0 Then
                sRtn = Trim(dsTemp.Tables(0).Rows(0).Item("DeviationMode"))
            End If

            Return sRtn
        End Function
#End Region

#Region " Save Ship-To AND Size Break-up "
        Private Function SaveSizeDetails(ByVal strQRPODtlID As String, ByVal strSaveDetail As String) As Boolean
            If Trim(strQRPODtlID) = "" OrElse Trim(strSaveDetail) = "" Then Return True
            Dim intSzLoop As Integer
            Dim sQry, strNewID, arr(), arrRow() As String
            arr = Split(strSaveDetail, "|")

            For intSzLoop = 0 To arr.Length - 1                             ' 0~Ship|1~Size|2~AvailableQty|3~AcceptedQty
                arrRow = Split(arr(intSzLoop), "~")
                If arrRow.Length < 5 Then ReDim Preserve arrRow(4)
                If Trim(arrRow(1)) = "" Then Continue For

                sQry = " SELECT pRowID FROM QRPOItemSizeDtl " & _
                    " WHERE QRPOItemDtlID  = '" & Trim(strQRPODtlID) & "' " & _
                    "       And SizeID  = '" & Trim(arrRow(1)) & "' "
                DataSet = CommonFxn.GetData(sQry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If Val(arrRow(2)) + Val(arrRow(3)) + Val(arrRow(4)) > 0 Then
                        strNewID = CommonFxn.GenerateNewID("QRPOItemSizeDtl")
                        sQry = " INSERT INTO QRPOItemSizeDtl " & _
                                " ( pRowID, LocID, QRPOItemDtlID, SizeID, AvailableQty, AcceptedQty, ShortStockQty, " & _
                                " recDirty, recEnable, recAddUser, recUser ) " & _
                                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(strQRPODtlID) & "', '" & Trim(arrRow(1)) & "'," & _
                                "  " & Val(arrRow(2)) & ", " & Val(arrRow(3)) & ", " & Val(arrRow(4)) & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                    End If
                Else
                    If Val(arrRow(2)) + Val(arrRow(3)) + Val(arrRow(4)) > 0 Then
                        sQry = " UPDATE QRPOItemSizeDtl SET " & _
                            " AvailableQty = " & Val(arrRow(2)) & ", AcceptedQty = " & Val(arrRow(3)) & ", ShortStockQty = " & Val(arrRow(4)) & "," & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "' "
                    Else
                        sQry = " DELETE QRPOItemSizeDtl WHERE pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "' "
                    End If
                End If
                If Trim(sQry) <> "" Then If CommonFxn.ExecuteQuery(sQry) < 0 Then Return False
            Next
            Return True
        End Function

        Private Function SaveShipToDetails(ByVal strQRPODtlID As String, ByVal strSaveDetail As String) As Boolean
            If Trim(strQRPODtlID) = "" OrElse Trim(strSaveDetail) = "" Then Return True
            Dim intSzLoop As Integer
            Dim sQry, strNewID, arr(), arrRow() As String
            arr = Split(strSaveDetail, "|")

            For intSzLoop = 0 To arr.Length - 1                            ' 0~Ship|1~Size|2~AvailableQty|3~AcceptedQty
                arrRow = Split(arr(intSzLoop), "~")
                If arrRow.Length < 5 Then ReDim Preserve arrRow(4)
                If Trim(arrRow(0)) = "" Then Continue For

                sQry = "Select pRowID From QRPOItemShipToDtl " & _
                    " Where QRPOItemDtlID  = '" & Trim(strQRPODtlID) & "' " & _
                    "       And ShipToID  = '" & Trim(arrRow(0)) & "' "
                DataSet = CommonFxn.GetData(sQry)
                sQry = ""
                If DataSet.Tables(0).Rows.Count < 1 Then
                    If Val(arrRow(2)) + Val(arrRow(3)) + Val(arrRow(4)) > 0 Then
                        strNewID = CommonFxn.GenerateNewID("QRPOItemShipToDtl")
                        sQry = "Insert into QRPOItemShipToDtl " & _
                                " ( pRowID, LocID, QRPOItemDtlID, ShipToID, AvailableQty, AcceptedQty, ShortStockQty, " & _
                                " recDirty, recEnable, recAddUser, recUser ) " & _
                                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(strQRPODtlID) & "', '" & Trim(arrRow(0)) & "', " & _
                                " " & Val(arrRow(2)) & ", " & Val(arrRow(3)) & ", " & Val(arrRow(4)) & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                    End If
                Else
                    If Val(arrRow(2)) + Val(arrRow(3)) + Val(arrRow(4)) > 0 Then
                        sQry = "Update QRPOItemShipToDtl Set " & _
                            " AvailableQty = " & Val(arrRow(2)) & ", " & _
                            " AcceptedQty = " & Val(arrRow(3)) & ", " & _
                            " ShortStockQty = " & Val(arrRow(4)) & ", " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "' "
                    Else
                        sQry = "Delete QRPOItemShipToDtl Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "' "
                    End If
                End If
                If Trim(sQry) <> "" Then If CommonFxn.ExecuteQuery(sQry) < 0 Then Return False
            Next
            Return True
        End Function

        Private Function SaveShipToSizeDetails(ByVal strQRPODtlID As String, ByVal strSaveDetail As String) As Boolean
            If Trim(strQRPODtlID) = "" OrElse Trim(strSaveDetail) = "" Then Return True
            Dim intSzLoop As Integer
            Dim sQry, strNewID, arr(), arrRow() As String
            arr = Split(strSaveDetail, "|")

            For intSzLoop = 0 To arr.Length - 1                            ' 0~Ship|1~Size|2~AvailableQty|3~AcceptedQty
                arrRow = Split(arr(intSzLoop), "~")
                If arrRow.Length < 5 Then ReDim Preserve arrRow(4)
                If Trim(arrRow(0)) = "" OrElse Trim(arrRow(1)) = "" Then Continue For

                sQry = "Select pRowID From QRPOItemShipToSizeDtl " & _
                   " Where QRPOItemDtlID  = '" & Trim(strQRPODtlID) & "' " & _
                   "       And ShipToID  = '" & Trim(arrRow(0)) & "' " & _
                   "       And SizeID  = '" & Trim(arrRow(1)) & "' "

                DataSet = CommonFxn.GetData(sQry)
                sQry = ""
                If DataSet.Tables(0).Rows.Count < 1 Then
                    If Val(arrRow(2)) + Val(arrRow(3)) + Val(arrRow(4)) > 0 Then
                        strNewID = CommonFxn.GenerateNewID("QRPOItemShipToSizeDtl")
                        sQry = "INSERT INTO QRPOItemShipToSizeDtl " & _
                                " ( pRowID, LocID, QRPOItemDtlID, ShipToID, SizeID, AvailableQty, AcceptedQty, ShortStockQty, " & _
                                " recDirty, recEnable, recAddUser, recUser ) " & _
                                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(strQRPODtlID) & "', '" & Trim(arrRow(0)) & "',  '" & Trim(arrRow(1)) & "', " & _
                                " " & Val(arrRow(2)) & ", " & Val(arrRow(3)) & ", " & Val(arrRow(4)) & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                    End If
                Else
                    If Val(arrRow(2)) + Val(arrRow(3)) + Val(arrRow(4)) > 0 Then
                        sQry = "Update QRPOItemShipToSizeDtl Set " & _
                            " AvailableQty = " & Val(arrRow(2)) & ", " & _
                            " AcceptedQty = " & Val(arrRow(3)) & ", " & _
                            " ShortStockQty = " & Val(arrRow(4)) & ", " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"

                    Else
                        sQry = "Delete QRPOItemShipToSizeDtl Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                    End If
                End If
                If Trim(sQry) <> "" Then If CommonFxn.ExecuteQuery(sQry) < 0 Then Return False
            Next
            Return True
        End Function
#End Region

#Region " Update PO TnA "
        Private Function UpdatePOTnATarget(ByVal intUpdatePOTnA As Integer, ByVal sPOItemDtlID As String, ByVal sPOTnARowID As String, ByVal sEstimatedDt As String, ByVal sInspectionDt As String) As Boolean
            Dim intDaysDifference As Integer
            Dim sSql As String

            ' 0~Do not Update|1~Always revise target date as per inspection planned|2~Revise target date, if planned earlier|3~Revise target date, if planned late
            If intUpdatePOTnA < 1 Then Return True
            If Trim(sInspectionDt) = "" Or Trim(sEstimatedDt) = "" Then Return True

            intDaysDifference = CommonFxn.DateCheck.GetDatesDifference(Trim(sEstimatedDt), Trim(sInspectionDt))

            If (intUpdatePOTnA = 1 And intDaysDifference = 0) _
                Or (intUpdatePOTnA = 2 And intDaysDifference > 0) _
                Or (intUpdatePOTnA = 3 And intDaysDifference < 0) Then Return True

            ' Set Activity Target Date in PO TnA
            sSql = " Update POTnA Set  " & _
                " EstimatedDt = '" & Trim(sInspectionDt) & "', " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(sPOTnARowID) & "' "
            CommonFxn.ExecuteQuery(sSql)

            If intDaysDifference > 0 Then   ' Extend / Recompute PO TnA END Date
                sSql = " Update POItemDtl Set EndDt = ISNULL((Select Max(POTnA.EstimatedDt) as EndDt From POTnA " & _
                    "                                           INNER JOIN GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID AND ISNULL(gd.numVal6,0) < 1 " & _
                    "                                           WHERE POTnA.POItemDtlRowID = POItemDtl.pRowID),EndDate) " & _
                    " WHERE pRowID = '" & Trim(sPOItemDtlID) & "' "
                CommonFxn.ExecuteQuery(sSql)
            End If

            Return True
        End Function

        Private Function UpdatePOTnAActual(ByVal strNewStatus As String, ByVal IsStatusChanged As Boolean) As Boolean
            Dim intLoop As Integer
            Dim sQry As String

            For intLoop = 0 To dtItemHdr.Rows.Count - 1
                ' ---- If Accepted Full - Update POTnA->Activity->ActualDt with InspectionDT ------------------------------------
                If dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") = 0 AndAlso InStr("__40__45__50__", "_" & Trim(strNewStatus) & "_") > 0 AndAlso dtItemHdr.Rows(intLoop).Item("IsSelected") > 0 Then
                    sQry = " Update POTnA Set  " & _
                        " ActualDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"))) & ", " & _
                        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & dtItemHdr.Rows(intLoop).Item("POTnARowID") & "'"
                    CommonFxn.ExecuteQuery(sQry)
                ElseIf InStr("__40__45__50__", "_" & Trim(strNewStatus) & "_") < 1 Then
                    ' ---- If this is the only Inspection, Reset PO TnA ----------------
                    POFxn.ResetQROnePOTnA(dtHdr.Rows(0).Item("pRowID"), dtHdr.Rows(0).Item("ActivityID"), dtItemHdr.Rows(intLoop).Item("POItemDtlRowID"), dtItemHdr.Rows(intLoop).Item("POTnARowID"))
                    ' ------------------------------------------------------------------
                End If
                ' ---------------------------------------------------------------------------------------------------------------
                If Not IsStatusChanged Then Continue For

                ' ---- Update POTnA->Activity->Comments -------------------------------------------------------------------------
                If InStr("__40__45__50__", "_" & Trim(strNewStatus) & "_") > 0 Then           ' Accepted or Accepted with Deviation
                    sQry = "" & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection is " _
                        & IIf(dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") = 0, "Completed", "Accepted")
                    If dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed") _
                        Or dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed") _
                        Or dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed") Then
                        sQry &= ", but Failed"
                    End If
                    sQry &= "." & Chr(13) & Chr(13)

                    sQry &= "" & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " is " & IIf(Trim(strNewStatus) = "50", "Accepted with Deviation", "Accepted") _
                        & " on " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & Chr(13) & Chr(13)
                    sQry &= "Summary:" _
                        & Chr(13) & " PO Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "," _
                        & Chr(13) & " Balance Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected"), "##,##0.####") & "," _
                        & Chr(13) & " Available Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "##,##0.####") & "," _
                        & Chr(13) & " Accepted Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "##,##0.####") & ". " & Chr(13) & Chr(13)

                    If dtItemHdr.Rows(intLoop).Item("AcceptedQty") > dtItemHdr.Rows(intLoop).Item("AvailableQty") Then
                        sQry &= Chr(13) & "Accepted Quantity is MORE than the Available Quantity."
                    End If
                    If dtItemHdr.Rows(intLoop).Item("AcceptedQty") > dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected") Then
                        sQry &= Chr(13) & "Accepted Quantity is MORE than the PO Balance Quantity."
                    End If
                    If dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("CriticalDefect") > 0 Then
                        sQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefect"), "##,##0") & " pieces have Critical Defects."
                    ElseIf dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("MajorDefect") > 0 Then
                        sQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("MajorDefect"), "##,##0") & " pieces have Major Defects."
                    ElseIf dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("MinorDefect") > 0 Then
                        sQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("MinorDefect"), "##,##0") & " pieces have Minor Defects."
                    End If

                ElseIf InStr("__60__62__65__", "_" & Trim(strNewStatus) & "_") > 0 Then ' Rejected / Resubmit
                    sQry = "Lot Rejected." & Chr(34) & Chr(13) _
                        & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " done on " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & " is Rejected."

                ElseIf Trim(strNewStatus) = "20" Then           ' Plan Aborted
                    sQry = "Inspection Aborted." & Chr(34) & Chr(13) _
                        & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & " has been Aborted."

                ElseIf Trim(strNewStatus) = "10" Then           ' Plan Ready
                    sQry = "Inspection Planned." & Chr(34) & Chr(13) _
                        & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " is planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & "."
                Else                                                            ' Making A Plan or Feedback Inprogress
                    sQry = ""
                End If
                If Trim(sQry) <> "" Then POFxn.InsertComment("41", dtItemHdr.Rows(intLoop).Item("POTnARowID"), sQry)
                ' ---------------------------------------------------------------------------------------------------------------
            Next

            POFxn.UpdateShipValue(Trim(strpRowID), 8)
            Return True
        End Function
#End Region

#Region " Delete Inspection "
        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            If Not POFxn.RemoveQualityReport(Trim(strpRowID)) Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "55~607"))
                intCloseMe = 0
                Exit Sub
            End If
            ErrorCode2Msg()
            intCloseMe = 1
            blnRefresh = True
        End Sub
#End Region

#Region " Server-side Buttons "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim sOldStatus, sNewStatus As String
            Dim IsStatusChanged As Boolean

            ' -- Initialize Variables ----------------------------------------------
            sNewStatus = Trim(dtHdr.Rows(0).Item("Status"))
            sOldStatus = Trim(Request("hdQRStatus"))
            IsStatusChanged = sNewStatus <> sOldStatus
            ' ----------------------------------------------------------------------

            ' -- UpDate PO Tna Actual ----------------------------------------------
            UpdatePOTnAActual(sNewStatus, IsStatusChanged)
            ' ----------------------------------------------------------------------

            ' -- Send Intimation ---------------------------------------------------
            If Page.IsPostBack AndAlso IsStatusChanged AndAlso InStr("__20__40__45__50__60__62__65__", "_" & Trim(sNewStatus) & "_") > 0 Then
                scScript &= " setTimeout(" & Chr(34) & "SetAttributeByID('btnVendorAcceptanceIntimation','','click','')" & Chr(34) & ",500); " & vbNewLine
            End If
            ' ----------------------------------------------------------------------
            blnRefresh = True
            ErrorCode2Msg("")
        End Sub

        Protected Sub btnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "55~608"))
                Exit Sub
            End If

            UpdatePOTnAActual(IIf(Val(dtHdr.Rows(0).Item("Status")) > 30, "30", "00"), True)
            strQry = " UPDATE QRFeedbackHdr SET " & _
               " Status = '" & IIf(Val(dtHdr.Rows(0).Item("Status")) > 30, "30", "00") & "', " & _
               " recApproveDt = null, recApproveUser = null, " & _
               " VendorAcceptanceOn = NULL, VendorAcceptanceIntimation = NULL, VendorAcceptanceHostAddress = NULL, " & _
               " VendorAppectanceByID = NULL, VendorAppectanceByName = NULL, VendorAppectanceByEmail = NULL, " & _
               " VendorAcceptanceComment = NULL, recDirty=1, recEnable=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
               " WHERE pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry, Trim(strpRowID), "Updation", "QRFeedbackHdr") < 0 Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~551"))
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            LoadDataTables()
            ErrorCode2Msg("")
            blnRefresh = True

            FrontObject.FindDropDown(cboStatus, dtHdr.Rows(0).Item("Status"))

        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            '' lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " QA Approval "
        Protected Sub btnQAApproval_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnQAApproval.ServerClick
            Dim ApprovalDate As String = ""
            If blnApprovalDate Then
                ApprovalDate = CommonFxn.DateCheck.GetStr2DateToSave(Request("hdApprovalDate"))
            End If
            If Not POFxn.SetQRApproveStatus(Trim(strpRowID), UCase(sender.Value) = "APPROVE", ApprovalDate) Then Exit Sub
            LoadDataTables()
            ErrorCode2Msg("")
            blnRefresh = True
        End Sub

        Protected Sub btnRefresh_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRefresh.ServerClick
            ' -- Intimate Inspector ---------------------------------------------
            If Val(Request("hdIntimateVendorAcceptance")) > 0 Then
                strQry = POFxn.QualityReport_SendIntimationViaMail(dtHdr.Rows(0), dtItemHdr, Nothing, intVendorAcceptance, _
                                       Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")), Trim(dtHdr.Rows(0).Item("VendorAcceptanceComment")), True, True)
                If Trim(strQry) <> "" Then
                    ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "55~609") & "<br />" & strQry)
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------
        End Sub
#End Region

#Region " Client Script "
        Protected Function BuildClientSideScript_InspectionReportEntryComments() As String
            Dim iLoop As Integer
            Dim strSomeScript, strValueID, strValueDescr As String

            strSomeScript = ""
            '' ---------- Initialize Grid ------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryComments_setVars(" & intMode & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtQRComment.Rows.Count - 1
                strValueID = IIf(Trim(dtQRComment.Rows(iLoop).Item("pRowID")) = "", "New" & iLoop, Trim(dtQRComment.Rows(iLoop).Item("pRowID")))
                strValueDescr = Replace(Replace(Replace(Trim(dtQRComment.Rows(iLoop).Item("Comments")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                    & "|" & Val(dtQRComment.Rows(iLoop).Item("RemoveFlag"))
                strSomeScript &= "InspectionReportEntryComments_addItem('" & strValueDescr & "', '" & strValueID & "');" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add a Default Row ----------------------------------------------------------------
            If dtQRComment.Rows.Count < 1 Then strSomeScript &= "InspectionReportEntryComments_AddComments(0);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryComments_SetIndex(InspectionReportEntryComments_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            Dim iTnAMinDays, iTnAMaxDays As Integer

            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InspectionReportEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('INSPECTIONENTRY', InspectionReportEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(" var _jsRecDirty = false, _jsIsUpdating = false; " & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~220") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~552") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~554") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~555", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~555", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~556", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~556", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~558") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~610") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~611") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~612", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~612", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~613", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~613", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~614", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~614", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~615", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~615", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~616", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~616", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~617", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~617", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~618", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~618", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~619", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~619", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~620") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~621", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~621", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~622", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~622", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~623", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~623", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~624", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~624", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~625", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~625", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~626", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~626", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~627", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~627", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~628", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~628", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~629", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~629", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~630", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~630", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~631", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~631", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~568", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~568", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~800", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~800", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~801", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~801", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~802", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~802", "second") & vbNewLine)

            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~803", "base") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~803", "second") & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Error Message ---------------------------------------------------
            sbScript.Append("jsErrorCode2Msg('');" & vbNewLine)
            sbScript.Append("function jsErrorCode2Msg(sMsg) {" & vbNewLine)
            sbScript.Append("   SetValueByID('" & lblErrorMsg.ClientID & "', 'html', sMsg);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & lblErrorMsg.ClientID & "', 'html', 'visibility', (IsBlank(sMsg) ? 'hidden' : ''));" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            ' ---- QR Inspection Entry ---------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntry_JS", "Scripts/InspectionReportEntry.js")

            iTnAMinDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMinDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")))
            iTnAMaxDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMaxDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")))
            sbScript.Append("InspectionReportEntry_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", '" & Trim(strOptionID) & "', " _
                & " '" & Trim(strpRowID) & "', '" & strQRStatus & "', " & intInspectionMode & ", " & intAQLFormula & ", " _
                & " " & int2InspectCartons & ", " & iTnAMinDays & ", " & iTnAMaxDays & ");" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- QR Inspection Comments ------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QRInspectionReportCommentsHTC_JS", "Scripts/InspectionReportEntryComments.js")
            sbScript.Append(BuildClientSideScript_InspectionReportEntryComments())
            ' ----------------------------------------------------------------------

            ' ---- QR Param JavaScript ---------------------------------------------
            sbScript.Append(QRParamFxn.jsQRParamScript())
            ' ----------------------------------------------------------------------

            ' ---- QR Production Status JavaScript ---------------------------------
            sbScript.Append(QRProductinStatusFxn.jsQRProductionStatusScript())
            ' ----------------------------------------------------------------------

            sbScript.Append(scScript & vbNewLine)

            ' ----- Digitals -------------------------------------------------------
            If blnDigital AndAlso Not dtDigitals Is Nothing Then
                'sbScript.Append(" var " & vbNewLine)
                Dim sVal As String = ""
                For i = 0 To dtDigitals.Rows.Count - 1
                    sVal &= IIf(Trim(sVal) <> "", "|!", "") & i & "~" & FrontObject.FixJSText(Trim(dtDigitals.Rows(i).Item("Val"))) & "~"
                    sVal &= Replace(CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot, Trim(dtDigitals.Rows(i).Item("PathToken"))) & "QRImages\" & _
                        Trim(dtDigitals.Rows(i).Item("ImageName")), "\", "\\") & "~" & Trim(dtDigitals.Rows(i).Item("PathToken")) & "~" & Trim(dtDigitals.Rows(i).Item("ImageName"))

                Next
                sbScript.Append("var Selected_QRPOItemHdrID = '';" & vbNewLine)
                sbScript.Append("var Selected_QRPOItemHdrID_ImageCount = 0;" & vbNewLine)
                sbScript.Append("var Show_ImageCount = 0;" & vbNewLine)
                sbScript.Append("InspectionReportEntry_ImgArray = '" & sVal & "'" & vbNewLine)
                sbScript.Append("InspectionReportEntry_ImgArray = InspectionReportEntry_ImgArray.split('|!');" & vbNewLine)
            End If
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("	_gsC1Win = '" & IIf(CBool(CommonFxn.User.ScreenType) AndAlso Trim(CommonFxn.User.Browser = "Safari"), "", c1WinControl.ClientID) & "'; " & vbNewLine)
            sbScript.Append("function pLoad() { " & vbNewLine)
            sbScript.Append(" _jsRecDirty = false; _jsIsUpdating = false;" & vbNewLine)
            sbScript.Append(" SetValueByID('hdQRPOItemHdrIDNotToUpdate','',''); " & vbNewLine)

            'sbScript.Append(" CalculateQuantityTotal(1); " & vbNewLine)

            If blnRefresh Then
                sbScript.Append(" SetParentValueByID('hdRowID', '', '" & Trim(strpRowID) & "'); " & vbNewLine)
                sbScript.Append(" SetParentAttributeByID('btnRefreshFromChild','','click',''); " & vbNewLine)
            End If

            If intCloseMe = 1 Then sbScript.Append(" CloseME();" & vbNewLine)
            If intOpenWindow = 1 Then sbScript.Append("OpenPOItemHelp('');" & vbNewLine)

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(980, screen.availHeight - 20, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

            ' ----- Handle any special character for Customer Item Descr field -----
            sbScript.Remove(0, sbScript.Length)
            sbScript.Append(vbNewLine)
            sbScript.Append("for(var i=0; i < " & dtItemHdr.Rows.Count & "; i++)" & vbNewLine)
            sbScript.Append("{" & vbNewLine)
            sbScript.Append("   SetValueByID('hdItemDescr_' + i,'', escape(GetValueByID('hdItemDescr_' + i)));" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            ScriptManager.RegisterOnSubmitStatement(Me, Me.GetType(), "SubmitScript", sbScript.ToString())
            ' ----------------------------------------------------------------------
        End Sub
#End Region

    End Class
End Namespace
