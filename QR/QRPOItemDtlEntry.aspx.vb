
Namespace BuyerEaseBH

    Partial Class QRPOItemDtlEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public dtHdr, dtQRItemHdr, dtQRItemDtl, dtPkgApperance, dtSamplePurpose, dtEnclPO, dtEnclPOItem, dtEnclTnA, dtTnADtl, dtPOSize, dtPOShip As DataTable
        Public dtDefects, dtOnSiteMeasurement, dtItemMeasurement, dtDigitalImage, dtFormConfig, dtSize, dtShip As DataTable

        Public strOptionID, strQRID, strItemID, strColorID, strQRPOItemDtlID, strQry As String
        Public intMode, intCloseMe, intLoop, intExShowNoShow, intInspectionMode, intDefectListType, intDefects As Integer
        Public blnRefresh, IsPOApprovalEnabled, blnSizeBreakUP, blnShipToBreakUP As Boolean
        Public blnCheckList, blnPackagingAppearance, blnPackagingMeasurement, blnCartonPackDetails, blnBarcodes, blnOnSiteTest, _
               blnWorkmanship, blnSamplePurpose, blnItemMeasurement, blnEnclosure, blnTestReport, blnDigital, blnSampleSizeCode, blnQRParam As Boolean
        Public dblGTOrderQty, dblGTInspectedQty, dblGTAvailQty, dblGTAcceptQty As Double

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
            Ajax.Utility.RegisterTypeForAjax(GetType(QRPOItemDtlEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strQRID = Trim(Request("QRHdrID"))
            strItemID = Trim(Request("ItemID"))
            strColorID = Trim(Request("ColorID"))
            strQRPOItemDtlID = Trim(Request("QRPOItemDtlID"))
            intMode = Val(Request("Mode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            '---------Check Rules ------------------------------------------------
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            '---------------------------------------------------------------------
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()
            btnSubmit.Attributes.Add("onclick", "return callSubmit()")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the Item and it\'s details from the Inspection Report?')")
            Me.Title = "Inspection Report (No." & FrontObject.removeZeros(strQRID, 3) & ") - Item Details"
            tdTopHeader.InnerText = Me.Title

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("INSPITEMDETAILS")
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
            Dim arrConfig() As String
            If Trim(strQRID) = "" Then Return False
            If Trim(strItemID) = "" AndAlso Trim(strQRPOItemDtlID) Then Return False

            ' ======== Load QR Header ======================================================================
            ' -------- Build Query ---------------------------------------------
            strQry = " Select QRHdr.POType, QRHdr.InspectionDt, QRHdr.InspectionMode, QRHdr.DefectListType, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(VenAss.DisplayName, '') as VendorAddress, QRHdr.VendorContact, " & _
                " ISNULL(shQR.UserName,'') As QR, ISNULL(gPOQAStatus.MainDescr,'') As POQAStatus, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " ISNULL(QRHdr.InspectionLevel, '') as InspectionLevelID, " & _
                " ISNULL(QRHdr.QLMajor,'') as QLMajorID, ISNULL(QRHdr.QLMinor, '') as QLMinorID, " & _
                " InspectionLevelDescr = (Case InsLevel.InspAbbrv When '' Then InsLevel.InspDescr Else InsLevel.InspAbbrv End), "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " (Case ISNULL(QRHdr.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            Else
                strQry &= " ISNULL((" & POFxn.GetQRTeamMode("QRHdr", CommonFxn.User.ID) & "),'-1') As TeamMode, "
            End If
            strQry &= " ISNULL(QRHdr.Status, '') as Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr " & _
                " From QRFeedbackhdr QRHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Left Join AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " Left Join AssoAddress VenAss On VenAss.pRowID = QRHdr.VendorAddress And AssoMainID = '02' And AddrType < 30 " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " Left Join GenMst gPOQAStatus On gPOQAStatus.pGenRowID = QRHdr.POQAStatusID And gPOQAStatus.GenId = '360' " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId And gActivity.GenId = '045' " & _
                " Left Join InsplvlHdr InsLevel On InsLevel.pRowID = QRHdr.InspectionLevel " & _
                " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " Where QRHdr.pRowID = '" & Trim(strQRID) & "'"
            If CommonFxn.User.ContactType > 0 Then
                strQry &= " And " & IIf(CommonFxn.User.ContactType = 2, "QRHdr.VendorID", "QRHdr.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then
                    strQry &= " And QRHdr.pRowID in (Select QRPOItemDtl.QRHdrID From QRPOItemDtl " & _
                        "               Inner Join POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
                        "               Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "               Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                        "               Where QRPOItemDtl.QRHdrID = QRHdr.pRowID " & _
                        "                   And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                        "                               = '" & Trim(CommonFxn.User.AssoContactID) & "' ) "
                End If
            End If
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return False
            If DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False

            ' ---- Initialize Variables ----------------------------------------
            intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))

            '' 0~Piece wise|1~Defect List|2~Check List|3~Defect List with Optional Details|4~Check List with Optional Details
            intDefectListType = Val(dtHdr.Rows(0).Item("DefectListType"))
            blnCheckList = intDefectListType > 2
            intDefectListType = IIf(intDefectListType = 2 Or intDefectListType = 4, 2, 1)
            ' ------------------------------------------------------------------
            ' ==============================================================================================

            ' ======== Load Item Details ===================================================================
            ' -------- Build Query ---------------------------------------------
            strQry = " SELECT ISNULL(QRItem.pRowID,'') as QRPOItemID, ISNULL(POItemDtl.ItemID,'') As ItemID, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, " & _
                "       ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                "       DtlItm.ProdID, ISNULL(gdProduct.MainDescr,'') As Product, " & _
                "       gdProduct.chrVal3 As ProdSubCatgID, gdSCatg.chrVal1 ProdCatgID, " & _
                "       POItemHdr.POID, ISNULL(POHdr.IIPONo,'') As PONo, " & _
                "       ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END)  As BuyerPONo, " & _
                "       Convert(int,POHdr.Status) As POStatus, " & _
                "       POItemDtl.pRowID As POItemDtlID, POItemDtl.POItemHdrID, POItemHdr.Status as ItemStatus, ISNULL(POItemHdr.Price,0) As RetailPrice, " & _
                "       ISNULL(POTnA.pRowID,'') As POTnARowID, POTnA.EstimatedDt, " & _
                "       " & _
                "       /* --------------  If Size or Port wise Quantities ----------------- */ " & _
                "       ISNULL(POItemHdr.SizeGroupID,'') as POSizeGroupID, ISNULL(POItemHdr.SizeGroupID, ISNULL(DtlItm.SizeGroupID,'')) As ItemSizeGroupID, " & _
                "           (Select Count(*) From POItemHdrShipToDtl Where POItemHdrShipToDtl.POItemHdrID =  POItemHdr.pRowID) As ShipToCount, " & _
                "       " & _
                "       /* --------------  Quantity Details -------------------------------- */ " & _
                "       ISNULL(POItemDtl.OrderQty,0) As OrderQty, ISNULL(POItemHdr.IPQty,0) As InnerQty, " & _
                "           ISNULL(POItemHdr.OPQty,0) As MasterQty, ISNULL(POItemHdr.PalletQty,0) As PalletQty, " & _
                "           [dbo].[fnCalcPack] (POItemDtl.OrderQty, POItemHdr.IPQty) As NoOfInner, " & _
                "           [dbo].[fnCalcPack] (POItemDtl.OrderQty, POItemHdr.OPQty) As NoOfMaster, " & _
                "           [dbo].[fnCalcPack] (POItemDtl.OrderQty, POItemHdr.PalletQty) As NoOfPallet, " & _
                "       " & _
                "       /* --------------  Logistic Details -------------------------------- */ " & _
                "       POItemHdr.IDescr, POItemHdr.IDimn, POItemHdr.BarCodeCaption, POItemHdr.UPCNo, POItemHdr.CBM, POItemHdr.Weight, " & _
                "       POItemHdr.IPDescr, POItemHdr.IPDimn,POItemHdr.InnerBarCode, POItemHdr.InnerBarCodeValue,  POItemHdr.IPCBM, POItemHdr.IPWt, POItemHdr.IPQty, " & _
                "       ISNULL(POItemHdr.MPType,'') as MPType, POItemHdr.OPDescr, POItemHdr.MstPackBarCode, POItemHdr.MstPackBarCodeValue, POItemHdr.OPCBM, POItemHdr.OPWt, POItemHdr.OPQty, " & _
                "       POItemHdr.PalletDescr, POItemHdr.PalletDimn, POItemHdr.PalletBarCode, POItemHdr.PalletBarCodeValue, POItemHdr.PalletCBM, POItemHdr.PalletWt, POItemHdr.PalletQty, " & _
                "       POItemHdr.WeightUnit, " & _
                "       /* ----------------------------------------------------------------- */ " & _
                "       " & _
                "       ISNULL((Select SUM(Case " & _
                "                   When QRH.Status in ('00','10') Then QRPO.OrderQty " & _
                "                   When QRH.Status in ('40','45','50') Then QRP.AcceptedQty " & _
                "                   Else QRP.AvailableQty " & _
                "               End) As EarlierInspected " & _
                "           From QRPOItemDtl QRP " & _
                "           Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID And QRH.ActivityID = QRHdr.ActivityID " & _
                "                   And QRH.Status in ('00','10','30','40','45','50') " & _
                "           Inner Join POItemDtl QRPO on QRPO.pRowID = QRP.POItemDtlRowID " & _
                "           Where QRP.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                "               And QRP.QRHdrID <> QRItem.QRHdrID),0) as EarlierInspected, " & _
                "       " & _
                "       QRItem.AvailableQty, QRItem.AcceptedQty, " & _
                "       QRItem.CriticalDefectsAllowed, QRItem.MajorDefectsAllowed, QRItem.MinorDefectsAllowed, " & _
                "       QRItem.CriticalDefect, QRItem.MajorDefect, QRItem.MinorDefect, " & _
                "       (QRItem.CriticalDefect+QRItem.MajorDefect+QRItem.MinorDefect) as TotalDefect, " & _
                "       ISNULL(QRHdr.ArrivalTime, '') As ArrivalTime, ISNULL(QRHdr.InspStartTime,'') As InspStartTime, " & _
                "       ISNULL(QRHdr.CompleteTime,'') As CompleteTime, QRItem.FurtherInspectionReqd, 0 As recDirty " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID  " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID  " & _
                " Left Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID  " & _
                " LEFT JOIN gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
                " LEFT JOIN GenMst gdSCatg on gdSCatg.pGenRowID = gdProduct.chrVal3 " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " WHERE QRItem.QRHdrID = '" & Trim(strQRID) & "' "
            If Trim(strQRPOItemDtlID) <> "" Then
                strQry &= " AND QRItem.pRowID = '" & Trim(strQRPOItemDtlID) & "' "
            Else : strQry &= " AND POItemDtl.ItemID = '" & Trim(strItemID) & "' AND ISNULL(POItemDtl.ColorID,'')  = '" & Trim(strColorID) & "' "
            End If
            ' ------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return False
            If DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtQRItemHdr = DataSet.Tables(0)
            ' ==============================================================================================

            LoadSubTables()

            ' ---- Set Mode ----------------------------------------------------
            If InStr("--20--40--45--50--60--62--65--", Trim(dtHdr.Rows(0).Item("Status"))) > 0 _
                    Or Val(dtHdr.Rows(0).Item("TeamMode")) > 0 _
                    Or Val(dtQRItemHdr.Rows(0).Item("POStatus")) <> IIf(IsPOApprovalEnabled, 70, 0) _
                    Or Val(dtQRItemHdr.Rows(0).Item("ItemStatus")) > 0 Then
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If
            btnSubmit.Visible = intMode > 0
            btnDelete.Visible = intMode > 0 And Trim(strQRPOItemDtlID) <> ""
            ' ------------------------------------------------------------------

            ' ---- Set Variables -----------------------------------------------
            blnQRParam = False : intDefects = 0

            blnPackagingAppearance = True ''  blnPackagingAppearance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingAppearance, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            blnPackagingMeasurement = True '' blnPackagingMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            blnCartonPackDetails = False '' blnPackagingMeasurement AndAlso FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.CartonPackDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            blnBarcodes = True '' blnBarcodes = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.BarcodeDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            blnOnSiteTest = True '' blnOnSiteTest = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.OnSiteTestsDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            blnWorkmanship = True '' blnWorkmanship = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.WorkmanshipAndDefectChecklist, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            blnSamplePurpose = True '' blnSamplePurpose = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SampleCollectedDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            blnItemMeasurement = False '' blnItemMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ItemMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            blnEnclosure = False '' blnEnclosure = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.EnclosureAsPerPurchaseOrder, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            blnTestReport = False '' blnTestReport = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.TestReportsAsPerTnA, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            blnDigital = True '' blnDigital = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.DigitalsPhotosImages, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            blnSizeBreakUP = False : blnShipToBreakUP = False
            'blnSizeBreakUP = Trim(dtQRItemHdr.Rows(0).Item("ItemSizeGroupID")) <> "" : blnShipToBreakUP = Val(dtQRItemHdr.Rows(0).Item("ShipToCount")) > 0
            'If FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))) <> FrontCommon.InspectionActivityGroup.Final Then
            '    ' 0~Not Applicable|1~Applicable
            '    If blnSizeBreakUP Then blnSizeBreakUP = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SizeWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
            '    If blnShipToBreakUP Then blnShipToBreakUP = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PortWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
            'End If

            blnSampleSizeCode = False
            '' 0~Show from Master|7~Show from Master + Feed
            '' blnSampleSizeCode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SampleSize, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 5
            ' ------------------------------------------------------------------

            ' ======================================================================================

            Return True
        End Function

        Private Function LoadSubTables() As Boolean
            Dim strWhere, strValue, arrValue() As String
            Dim dL, dB, dH, dWt, dQty As Double

            strWhere = ""
            ' -- Build Where ---------------------------------------------------
            If Trim(strQRPOItemDtlID) <> "" Then
                strWhere &= " AND Dtl0.QRPOItemDtlID = '" & Trim(strQRPOItemDtlID) & "' "
            Else : strWhere &= " AND Dtl0.ItemID = '" & Trim(strItemID) & "' AND ISNULL(Dtl0.ColorID,'')  = '" & Trim(strColorID) & "' "
            End If
            ' ------------------------------------------------------------------

            ' *********************** Load Item Details **************************************************
            ' == Table 0 = Misc Details ============================================================
            strQry = " SELECT "
            ' --------------  5.1 Quantity Details --------------------------------
            strQry &= " ISNULL(Dtl0.Qty_Remark,'') As Qty_Remark, "
            '' " & IIf(dL > 0, dL, "null") & "
            '' Order Qty
            strQry &= " " & IIf(Val(dtQRItemHdr.Rows(0).Item("NoOfPallet")) > 0, Val(dtQRItemHdr.Rows(0).Item("NoOfPallet")), "null") & " As Qty_Pallet_Order_Qty, " & _
                " " & IIf(Val(dtQRItemHdr.Rows(0).Item("NoOfMaster")) > 0, Val(dtQRItemHdr.Rows(0).Item("NoOfMaster")), "null") & " As Qty_Master_Order_Qty, " & _
                " " & IIf(Val(dtQRItemHdr.Rows(0).Item("NoOfInner")) > 0, Val(dtQRItemHdr.Rows(0).Item("NoOfInner")), "null") & " As Qty_Inner_Order_Qty, " & _
                " " & Val(dtQRItemHdr.Rows(0).Item("OrderQty")) & " As Qty_Unit_Order_Qty, " & _
                " " & Val(dtQRItemHdr.Rows(0).Item("EarlierInspected")) & " As Qty_Unit_Inspected_Qty, "

            '' Packed Qty
            strQry &= " ISNULL(dtl0.Qty_Pallet_Packed_Qty,0) As Qty_Pallet_Packed_Qty, ISNULL(dtl0.Qty_Pallet_Packed_Page,0) As Qty_Pallet_Packed_Page, " & _
                " ISNULL(dtl0.Qty_Master_Packed_Qty,0) As Qty_Master_Packed_Qty, ISNULL(dtl0.Qty_Master_Packed_Page,0) As Qty_Master_Packed_Page, " & _
                " ISNULL(dtl0.Qty_Inner_Packed_Qty,0) As Qty_Inner_Packed_Qty, ISNULL(dtl0.Qty_Inner_Packed_Page,0) As Qty_Inner_Packed_Page, " & _
                " ISNULL(dtl0.Qty_Unit_Packed_Qty,0) As Qty_Unit_Packed_Qty, ISNULL(dtl0.Qty_Unit_Packed_Page,0) As Qty_Unit_Packed_Page, "

            '' Unpacke Qty
            strQry &= " ISNULL(dtl0.Qty_Unit_Unpacked_Qty,0) As Qty_Unit_Unpacked_Qty, ISNULL(dtl0.Qty_Unit_Unpacked_Page,0) As Qty_Unit_Unpacked_Page, "

            '' Unfinished Qty
            strQry &= " ISNULL(dtl0.Qty_Unit_Unfinished_Qty,0) As Qty_Unit_Unfinished_Qty, ISNULL(dtl0.Qty_Unit_Unfinished_Page,0) As Qty_Unit_Unfinished_Page, "

            '' Offered Qty
            strQry &= " " & Val(dtQRItemHdr.Rows(0).Item("AvailableQty")) & " As Qty_Unit_Offered_Qty, ISNULL(dtl0.Qty_Unit_Offered_Page,0) As Qty_Unit_Offered_Page, "

            '' Accepted Qty
            strQry &= " " & Val(dtQRItemHdr.Rows(0).Item("AcceptedQty")) & " As Qty_Unit_Accepted_Qty, ISNULL(dtl0.Qty_Unit_Accepted_Page,0) As Qty_Unit_Accepted_Page, "

            '' PO Short Qty
            strQry &= " ISNULL(dtl0.Qty_Unit_POShort_Qty,0) As Qty_Unit_POShort_Qty, ISNULL(dtl0.Qty_Unit_POShort_Page,0) As Qty_Unit_POShort_Page, "
            ' ---------------------------------------------------------------------

            ' --------------  5.2 Packaging Appearance and Labelling --------------
            strQry &= " ISNULL(Dtl0.PKG_App_InspectionLevelID,QRHdr.InspectionLevel) As PKG_App_InspectionLevelID, ISNULL(Dtl0.PKG_App_InspectionResultID,'') As PKG_App_InspectionResultID, " & _
                " ISNULL(Dtl0.PKG_App_Remark,'') As PKG_App_Remark, " & _
                " " & _
                " ISNULL(Dtl0.PKG_App_Pallet_SampleSizeID,'') As PKG_App_Pallet_SampleSizeID, ISNULL(Dtl0.PKG_App_Pallet_SampleSizeValue, 0) As PKG_App_Pallet_SampleSizeValue, " & _
                " ISNULL(Dtl0.PKG_App_Pallet_InspectionResultID,'') As PKG_App_Pallet_InspectionResultID, " & _
                " ISNULL(Dtl0.PKG_App_Master_SampleSizeID,'') As PKG_App_Master_SampleSizeID, ISNULL(Dtl0.PKG_App_Master_SampleSizeValue, 0) As PKG_App_Master_SampleSizeValue, " & _
                " ISNULL(Dtl0.PKG_App_Master_InspectionResultID,'') As PKG_App_Master_InspectionResultID, " & _
                " ISNULL(Dtl0.PKG_App_Inner_SampleSizeID,'') As PKG_App_Inner_SampleSizeID, ISNULL(Dtl0.PKG_App_Inner_SampleSizeValue, 0) As PKG_App_Inner_SampleSizeValue, " & _
                " ISNULL(Dtl0.PKG_App_Inner_InspectionResultID,'') As PKG_App_Inner_InspectionResultID, " & _
                " ISNULL(Dtl0.PKG_App_Unit_SampleSizeID,'') As PKG_App_Unit_SampleSizeID, ISNULL(Dtl0.PKG_App_Unit_SampleSizeValue, 0) As PKG_App_Unit_SampleSizeValue, " & _
                " ISNULL(Dtl0.PKG_App_Unit_InspectionResultID,'') As PKG_App_Unit_InspectionResultID, " & _
                " ISNULL(Dtl0.PKG_App_ShippingMark_SampleSizeID,'') As PKG_App_ShippingMark_SampleSizeID, ISNULL(Dtl0.PKG_App_ShippingMark_SampleSizeValue, 0) As PKG_App_ShippingMark_SampleSizeValue, " & _
                " ISNULL(Dtl0.PKG_App_ShippingMark_InspectionResultID,'') As PKG_App_ShippingMark_InspectionResultID, "
            ' ---------------------------------------------------------------------

            ' --------------  5.3 Packaging Measurement, Weight And Quantity ------
            strQry &= " ISNULL(Dtl0.PKG_Me_InspectionLevelID,QRHdr.InspectionLevel) As PKG_Me_InspectionLevelID, ISNULL(Dtl0.PKG_Me_InspectionResultID,'') As PKG_Me_InspectionResultID, " & _
                " ISNULL(Dtl0.PKG_Me_Remark,'') As PKG_Me_Remark, "

            '' Pallet Measurements
            dL = dB = dH = dWt = dQty = 0
            arrValue = Trim(dtQRItemHdr.Rows(0).Item("PalletDimn")).Split("x")
            If arrValue.Length < 4 Then ReDim Preserve arrValue(3)
            dL = Val(arrValue(1)) : dB = Val(arrValue(2)) : dH = Val(arrValue(3))
            dWt = Val(dtQRItemHdr.Rows(0).Item("PalletWt"))
            dQty = Val(dtQRItemHdr.Rows(0).Item("PalletQty"))

            strQry &= " ISNULL(Dtl0.PKG_Me_Pallet_SampleSizeID,'') As PKG_Me_Pallet_SampleSizeID, " & _
                " ISNULL(Dtl0.PKG_Me_Pallet_SampleSizeValue,0) As PKG_Me_Pallet_SampleSizeValue, " & _
                " ISNULL(Dtl0.PKG_Me_Pallet_InspectionResultID,'') As PKG_Me_Pallet_InspectionResultID, " & _
                " " & IIf(dL > 0, dL, "null") & " As PKG_Me_Pallet_SpecificationL, " & _
                " " & IIf(dB > 0, dB, "null") & " As PKG_Me_Pallet_SpecificationB, " & _
                " " & IIf(dH > 0, dH, "null") & " As PKG_Me_Pallet_SpecificationH, " & _
                " " & IIf(dWt > 0, dWt, "null") & " As PKG_Me_Pallet_SpecificationWt, " & _
                " " & IIf(dQty > 0, dQty, "null") & " As PKG_Me_Pallet_SpecificationQty, " & _
                " ISNULL(Dtl0.PKG_Me_Pallet_FindingL," & dL & ") As PKG_Me_Pallet_FindingL, " & _
                " ISNULL(Dtl0.PKG_Me_Pallet_FindingB," & dB & ") As PKG_Me_Pallet_FindingB, " & _
                " ISNULL(Dtl0.PKG_Me_Pallet_FindingH," & dH & ") As PKG_Me_Pallet_FindingH, " & _
                " ISNULL(Dtl0.PKG_Me_Pallet_FindingWt," & dWt & ") As PKG_Me_Pallet_FindingWt, " & _
                " ISNULL(Dtl0.PKG_Me_Pallet_FindingQty," & dQty & ") As PKG_Me_Pallet_FindingQty, " & _
                " ISNULL(Dtl0.PKG_Me_Pallet_AvailableQty,0) As PKG_Me_Pallet_AvailableQty," & _
                " ISNULL(Dtl0.PKG_Me_Pallet_InspectedQty,0) As PKG_Me_Pallet_InspectedQty, " & _
                " ISNULL(Dtl0.PKG_Me_Pallet_AcceptedQty,0) As PKG_Me_Pallet_AcceptedQty, "

            '' Master Measurements
            dL = dB = dH = dWt = dQty = 0
            arrValue = Trim(dtQRItemHdr.Rows(0).Item("OPDescr")).Split("x")
            If arrValue.Length < 4 Then ReDim Preserve arrValue(3)
            dL = Val(arrValue(1)) : dB = Val(arrValue(2)) : dH = Val(arrValue(3))
            dWt = Val(dtQRItemHdr.Rows(0).Item("OPWt"))
            dQty = Val(dtQRItemHdr.Rows(0).Item("OPQty"))

            strQry &= " ISNULL(Dtl0.PKG_Me_Master_SampleSizeID,'') As PKG_Me_Master_SampleSizeID, " & _
                " ISNULL(Dtl0.PKG_Me_Master_SampleSizeValue,0) As PKG_Me_Master_SampleSizeValue, " & _
                " ISNULL(Dtl0.PKG_Me_Master_InspectionResultID,'') As PKG_Me_Master_InspectionResultID, " & _
                " " & IIf(dL > 0, dL, "null") & " As PKG_Me_Master_SpecificationL, " & _
                " " & IIf(dB > 0, dB, "null") & " As PKG_Me_Master_SpecificationB, " & _
                " " & IIf(dH > 0, dH, "null") & " As PKG_Me_Master_SpecificationH, " & _
                " " & IIf(dWt > 0, dWt, "null") & " As PKG_Me_Master_SpecificationWt, " & _
                " " & IIf(dQty > 0, dQty, "null") & " As PKG_Me_Master_SpecificationQty, " & _
                " ISNULL(Dtl0.PKG_Me_Master_FindingL," & dL & ") As PKG_Me_Master_FindingL, " & _
                " ISNULL(Dtl0.PKG_Me_Master_FindingB," & dB & ") As PKG_Me_Master_FindingB, " & _
                " ISNULL(Dtl0.PKG_Me_Master_FindingH," & dH & ") As PKG_Me_Master_FindingH, " & _
                " ISNULL(Dtl0.PKG_Me_Master_FindingWt," & dWt & ") As PKG_Me_Master_FindingWt, " & _
                " ISNULL(Dtl0.PKG_Me_Master_FindingQty," & dQty & ") As PKG_Me_Master_FindingQty, " & _
                " ISNULL(Dtl0.PKG_Me_Master_AvailableQty,0) As PKG_Me_Master_AvailableQty," & _
                " ISNULL(Dtl0.PKG_Me_Master_InspectedQty,0) As PKG_Me_Master_InspectedQty, " & _
                " ISNULL(Dtl0.PKG_Me_Master_AcceptedQty,0) As PKG_Me_Master_AcceptedQty, "

            '' Inner Measurements
            dL = dB = dH = dWt = dQty = 0
            arrValue = Trim(dtQRItemHdr.Rows(0).Item("IPDimn")).Split("x")
            If arrValue.Length < 4 Then ReDim Preserve arrValue(3)
            dL = Val(arrValue(1)) : dB = Val(arrValue(2)) : dH = Val(arrValue(3))
            dWt = Val(dtQRItemHdr.Rows(0).Item("IPWt"))
            dQty = Val(dtQRItemHdr.Rows(0).Item("IPQty"))

            strQry &= " ISNULL(Dtl0.PKG_Me_Inner_SampleSizeID,'') As PKG_Me_Inner_SampleSizeID, " & _
                " ISNULL(Dtl0.PKG_Me_Inner_SampleSizeValue,0) As PKG_Me_Inner_SampleSizeValue, " & _
                " ISNULL(Dtl0.PKG_Me_Inner_InspectionResultID,'') As PKG_Me_Inner_InspectionResultID, " & _
                " " & IIf(dL > 0, dL, "null") & " As PKG_Me_Inner_SpecificationL, " & _
                " " & IIf(dB > 0, dB, "null") & " As PKG_Me_Inner_SpecificationB, " & _
                " " & IIf(dH > 0, dH, "null") & " As PKG_Me_Inner_SpecificationH, " & _
                " " & IIf(dWt > 0, dWt, "null") & " As PKG_Me_Inner_SpecificationWt, " & _
                " " & IIf(dQty > 0, dQty, "null") & " As PKG_Me_Inner_SpecificationQty, " & _
                " ISNULL(Dtl0.PKG_Me_Inner_FindingL," & dL & ") As PKG_Me_Inner_FindingL, " & _
                " ISNULL(Dtl0.PKG_Me_Inner_FindingB," & dB & ") As PKG_Me_Inner_FindingB, " & _
                " ISNULL(Dtl0.PKG_Me_Inner_FindingH," & dH & ") As PKG_Me_Inner_FindingH, " & _
                " ISNULL(Dtl0.PKG_Me_Inner_FindingWt," & dWt & ") As PKG_Me_Inner_FindingWt, " & _
                " ISNULL(Dtl0.PKG_Me_Inner_FindingQty," & dQty & ") As PKG_Me_Inner_FindingQty, " & _
                " ISNULL(Dtl0.PKG_Me_Inner_AvailableQty,0) As PKG_Me_Inner_AvailableQty," & _
                " ISNULL(Dtl0.PKG_Me_Inner_InspectedQty,0) As PKG_Me_Inner_InspectedQty, " & _
                " ISNULL(Dtl0.PKG_Me_Inner_AcceptedQty,0) As PKG_Me_Inner_AcceptedQty, "

            '' Item Measurements
            dL = dB = dH = dWt = dQty = 0
            arrValue = Trim(dtQRItemHdr.Rows(0).Item("IDimn")).Split("x")
            If arrValue.Length < 4 Then ReDim Preserve arrValue(3)
            dL = Val(arrValue(1)) : dB = Val(arrValue(2)) : dH = Val(arrValue(3))
            dWt = Val(dtQRItemHdr.Rows(0).Item("Weight"))
            dQty = 0

            strQry &= " ISNULL(Dtl0.PKG_Me_Unit_SampleSizeID,'') As PKG_Me_Unit_SampleSizeID, " & _
                " ISNULL(Dtl0.PKG_Me_Unit_SampleSizeValue,0) As PKG_Me_Unit_SampleSizeValue, " & _
                " ISNULL(Dtl0.PKG_Me_Unit_InspectionResultID,'') As PKG_Me_Unit_InspectionResultID, " & _
                " " & IIf(dL > 0, dL, "null") & " As PKG_Me_Unit_SpecificationL, " & _
                " " & IIf(dB > 0, dB, "null") & " As PKG_Me_Unit_SpecificationB, " & _
                " " & IIf(dH > 0, dH, "null") & " As PKG_Me_Unit_SpecificationH, " & _
                " " & IIf(dWt > 0, dWt, "null") & " As PKG_Me_Unit_SpecificationWt, " & _
                " ISNULL(Dtl0.PKG_Me_Unit_FindingL," & dL & ") As PKG_Me_Unit_FindingL, " & _
                " ISNULL(Dtl0.PKG_Me_Unit_FindingB," & dB & ") As PKG_Me_Unit_FindingB, " & _
                " ISNULL(Dtl0.PKG_Me_Unit_FindingH," & dH & ") As PKG_Me_Unit_FindingH, " & _
                " ISNULL(Dtl0.PKG_Me_Unit_FindingWt," & dWt & ") As PKG_Me_Unit_FindingWt, "
            ' ---------------------------------------------------------------------

            ' -------------- 5.4 Barcode ------------------------------------
            strQry &= " ISNULL(Dtl0.Barcode_InspectionLevelID,QRHdr.InspectionLevel) As Barcode_InspectionLevelID, " & _
                " ISNULL(Dtl0.Barcode_InspectionResultID,'') As Barcode_InspectionResultID, " & _
                " ISNULL(Dtl0.Barcode_Remark,'') As Barcode_Remark, "

            '' Pallet Barcode
            strValue = Trim(dtQRItemHdr.Rows(0).Item("PalletBarCodeValue"))
            strQry &= " ISNULL(Dtl0.Barcode_Pallet_SampleSizeID,'') As Barcode_Pallet_SampleSizeID, " & _
                " ISNULL(Dtl0.Barcode_Pallet_SampleSizeValue,0) As Barcode_Pallet_SampleSizeValue, " & _
                " ISNULL(Dtl0.Barcode_Pallet_InspectionResultID,'') As Barcode_Pallet_InspectionResultID, " & _
                " '" & IIf(Trim(strValue) <> "", Replace(Trim(strValue), "'", "''"), "-- Not Specified --") & "' As Barcode_Pallet_Specification, " & _
                " ISNULL(Dtl0.Barcode_Pallet_Visual,'" & Replace(Trim(strValue), "'", "''") & "') As Barcode_Pallet_Visual, " & _
                " ISNULL(Dtl0.Barcode_Pallet_Scan,'') As Barcode_Pallet_Scan, "

            '' Master Barcode
            strValue = Trim(dtQRItemHdr.Rows(0).Item("MstPackBarCodeValue"))
            strQry &= " ISNULL(Dtl0.Barcode_Master_SampleSizeID,'') As Barcode_Master_SampleSizeID, " & _
                " ISNULL(Dtl0.Barcode_Master_SampleSizeValue, 0) As Barcode_Master_SampleSizeValue, " & _
                " ISNULL(Dtl0.Barcode_Master_InspectionResultID,'') As Barcode_Master_InspectionResultID, " & _
                " '" & IIf(Trim(strValue) <> "", Replace(Trim(strValue), "'", "''"), "-- Not Specified --") & "' As Barcode_Master_Specification, " & _
                " ISNULL(Dtl0.Barcode_Master_Visual,'" & Replace(Trim(strValue), "'", "''") & "') As Barcode_Master_Visual, " & _
                " ISNULL(Dtl0.Barcode_Master_Scan,'') As Barcode_Master_Scan, "

            '' Inner Barcode
            strValue = Trim(dtQRItemHdr.Rows(0).Item("InnerBarCodeValue"))
            strQry &= " ISNULL(Dtl0.Barcode_Inner_SampleSizeID,'') As Barcode_Inner_SampleSizeID, " & _
                " ISNULL(Dtl0.Barcode_Inner_SampleSizeValue,0) As Barcode_Inner_SampleSizeValue, " & _
                " ISNULL(Dtl0.Barcode_Inner_InspectionResultID,'') As Barcode_Inner_InspectionResultID, " & _
                " '" & IIf(Trim(strValue) <> "", Replace(Trim(strValue), "'", "''"), "-- Not Specified --") & "' As Barcode_Inner_Specification, " & _
                " ISNULL(Dtl0.Barcode_Inner_Visual,'" & Replace(Trim(strValue), "'", "''") & "') As Barcode_Inner_Visual, " & _
                " ISNULL(Dtl0.Barcode_Inner_Scan,'') As Barcode_Inner_Scan, "

            '' Item Barcode
            strValue = Trim(dtQRItemHdr.Rows(0).Item("UPCNo"))
            strQry &= " ISNULL(Dtl0.Barcode_Unit_SampleSizeID,'') As Barcode_Unit_SampleSizeID, " & _
                " ISNULL(Dtl0.Barcode_Unit_SampleSizeValue,0) As Barcode_Unit_SampleSizeValue, " & _
                " ISNULL(Dtl0.Barcode_Unit_InspectionResultID,'') As Barcode_Unit_InspectionResultID, " & _
                " '" & IIf(Trim(strValue) <> "", Replace(Trim(strValue), "'", "''"), "-- Not Specified --") & "' As Barcode_Unit_Specification, " & _
                " ISNULL(Dtl0.Barcode_Unit_Visual,'" & Replace(Trim(strValue), "'", "''") & "') As Barcode_Unit_Visual, " & _
                " ISNULL(Dtl0.Barcode_Unit_Scan,'') As Barcode_Unit_Scan, "
            ' ---------------------------------------------------------------------

            ' --------------  5.3 Packaging Measurement, Weight And Quantity ------
            strQry &= " ISNULL(Dtl0.OnSiteTest_InspectionResultID,'') As OnSiteTest_InspectionResultID, " & _
            " ISNULL(Dtl0.OnSiteTest_Remark,'') As OnSiteTest_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.6 Workman Ship ------------------------------------
            strQry &= " ISNULL(Dtl0.WorkmanShip_QRInspectionLevel,QRHdr.InspectionLevel) As WorkmanShip_QRInspectionLevel, " & _
                " ISNULL(Dtl0.WorkmanShip_QLMajor,QRHdr.QLMajor) As WorkmanShip_QLMajor, " & _
                " ISNULL(Dtl0.WorkmanShip_QLMinor,QRHdr.QLMinor) As WorkmanShip_QLMinor, " & _
                " ISNULL(Dtl0.WorkmanShip_SampleSizeID,'') As WorkmanShip_SampleSizeID, " & _
                " ISNULL(Dtl0.WorkmanShip_InspectionResultID,'') As WorkmanShip_InspectionResultID, " & _
                " ISNULL(Dtl0.WorkmanShip_Remark,'') As WorkmanShip_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.8 Digital Images ----------------------------------
            strQry &= " ISNULL(DtlImage.ImageName,'') As DefaultImageName, ISNULL(Dtl0.DefaultImageRowID,'') As DefaultImageRowID, "
            ' ---------------------------------------------------------------------

            ' -- Finalize Query ---------------------------------------------------
            strQry &= " ISNULL(Dtl0.Overall_InspectionResultID,'') As Overall_InspectionResultID, ISNULL(Dtl0.pRowID,'') As pRowID " & _
                " FROM QRFeedbackhdr QRHdr " & _
                " LEFT JOIN QRPOItemDtl0 Dtl0 on Dtl0.QRHdrID = QRHdr.pRowID " & strWhere & " " & _
                " LEFT JOIN QRPOItemDtl_Image DtlImage on DtlImage.pRowID = Dtl0.DefaultImageRowID " & _
                " WHERE QRHdr.pRowID = '" & Trim(strQRID) & "' "
            ' ---------------------------------------------------------------------
            ' ======================================================================================

            ' -- Packaging Appearance - Label Description ----------------------
            strQry &= "               " & Chr(253) & "                " & _
                " SELECT dtl0.pRowID, ISNULL(dtl0.DescrID,'') As DescrID, ISNULL(gd.MainDescr,'') As DescrIDDs, " & _
                "    ISNULL(dtl0.SampleSizeID,'') As SampleSizeID,  ISNULL(dtl0.SampleSizeValue,0) As SampleSizeValue, " & _
                " ISNULL(dtl0.InspectionResultID,'') As InspectionResultID, 0 As recDirty " & _
                " FROM QRPOItemDtl_PKG_App_Details dtl0 " & _
                " INNER JOIN GenMst gd ON gd.GenID = '550' AND gd.pGenRowID = dtl0.DescrID  " & _
                " WHERE dtl0.QRHdrID = '" & Trim(strQRID) & "' " & strWhere & " " & _
                "         UNION            " & _
                " SELECT '' As pRowID, gd.pGenRowID As DescrID, ISNULL(gd.MainDescr,'') As DescrIDDs, " & _
                "      '' As SampleSizeID, 0 As SampleSizeValue, '' As InspectionResultID, 0 As recDirty " & _
                " FROM GenMst gd " & _
                " WHERE gd.GenID = '550' AND gd.recEnable = 1 " & _
                "   And gd.pGenRowID NOT IN (SELECT dtl0.DescrID FROM QRPOItemDtl_PKG_App_Details dtl0 " & _
                "                               WHERE dtl0.QRHdrID = '" & Trim(strQRID) & "' " & strWhere & " " & _
                "                                   AND gd.pGenRowID = dtl0.DescrID " & _
                "                       ) " & _
                " ORDER BY DescrID "
            ' ------------------------------------------------------------------

            ' -- Sample Purpose ------------------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " SELECT dtl0.pRowID, ISNULL(dtl0.SamplePurposeID,'') As SamplePurposeID, ISNULL(gd.MainDescr,'') As SamplePurposeDs, " & _
                "    ISNULL(dtl0.SampleNumber, 0) As SampleNumber, 1 As recEnable, 0 As recDirty " & _
                " FROM QRPOItemDtl_Sample_Purpose dtl0 " & _
                " INNER JOIN GenMst gd ON gd.GenID = '540' AND gd.pGenRowID = dtl0.SamplePurposeID  " & _
                " WHERE dtl0.QRHdrID = '" & Trim(strQRID) & "' " & strWhere & " " & _
                " ORDER BY SamplePurposeDs "
            ' ------------------------------------------------------------------

            ' -- On-site Test - Measurements -----------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " SELECT dtl0.pRowID, dtl0.OnSiteTestID, ISNULL(gTest.MainDescr,'') As OnSiteTestDs, ISNULL(dtl0.InspectionLevelID,QRHdr.InspectionLevel) As InspectionLevelID, " & _
                "       ISNULL(dtl0.SampleSizeID,'') As SampleSizeID, ISNULL(dtl0.SampleSizeValue,0) As SampleSizeValue, ISNULL(dtl0.InspectionResultID,'') As InspectionResultID, " & _
                "       1 As recEnable, 0 As recDirty " & _
                " FROM QRPOItemDtl_OnSite_Test dtl0 " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = dtl0.QRHdrID " & _
                "   LEFT JOIN GenMst gTest on gTest.pGenRowID = dtl0.OnSiteTestID " & _
                " WHERE dtl0.QRHdrID = '" & Trim(strQRID) & "' " & strWhere & " " & _
                " ORDER BY dtl0.pRowID "
            ' ------------------------------------------------------------------

            ' -- Item - Measurements -------------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " SELECT dtl0.pRowID, dtl0.ItemMeasurementDescr, ISNULL(dtl0.SampleSizeID,'') As SampleSizeID, ISNULL(dtl0.SampleSizeValue, 0) As SampleSizeValue, " & _
                "   ISNULL(dtl0.Finding,'') As Finding, ISNULL(dtl0.InspectionResultID,'') As InspectionResultID, " & _
                "       1 As recEnable, 0 As recDirty " & _
                " FROM QRPOItemDtl_ItemMeasurement dtl0 " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = dtl0.QRHdrID " & _
                " WHERE dtl0.QRHdrID = '" & Trim(strQRID) & "' " & strWhere & " " & _
                " ORDER BY dtl0.pRowID "
            ' ------------------------------------------------------------------

            ' -- Images --------------------------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " SELECT dtl0.pRowID, ISNULL(dtl0.Title,'') As ImgTitle, " & _
                "       ISNULL(dtl0.ImageName,'') As ImgName, ISNULL(dtl0.ImageExtn,'') As ImageExtn, " & _
                "       1 As recEnable, 0 As recDirty " & _
                " FROM QRPOItemDtl_Image dtl0 " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = dtl0.QRHdrID " & _
                " WHERE dtl0.QRHdrID = '" & Trim(strQRID) & "' " & strWhere & " " & _
                " ORDER BY dtl0.pRowID "
            ' ------------------------------------------------------------------

            ' ----- Load All Applicable Defect Points --------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select ISNULL(dtl0.pRowID,'') As pRowID, ISNULL(dtl0.CriticalDefect,0) As CriticalDefect, " & _
                " ISNULL(dtl0.MajorDefect,0) As MajorDefect, ISNULL(dtl0.MinorDefect,0) As MinorDefect, " & _
                " (ISNULL(dtl0.CriticalDefect,0)+ISNULL(dtl0.MajorDefect,0)+ISNULL(dtl0.MinorDefect,0)) as TotalDefects, " & _
                " ISNULL(dtl0.DefectComments,'') As DefectComments, " & _
                " ISNULL(DM.pRowID,'') as DefectID, ISNULL(dtl0.DefectName, ISNULL(DM.DefectName,'')) As DefectName, " & _
                " ISNULL(dtl0.DefectCode, ISNULL(DM.Code,'')) as DefectCode, " & _
                " Convert(varchar(500), '') As DefectMessage,  DM.chkCritical, DM.chkMajor, DM.chkMinor, " & _
                " IsNull(dtl0.CriticalType, DM.ChkCritical) As CriticalType, " & _
                " IsNull(dtl0.MajorType, DM.ChkMajor) As MajorType,  " & _
                " IsNull(dtl0.MinorType, DM.ChkMinor) As MinorType,  " & _
                " 0 As RemoveFlag, 0 As recDirty " & _
                " From DefectMaster DM " & _
                " " & IIf(intDefectListType = 2, "Left", "Inner") & " Join QRAuditBatchDetails dtl0 " & _
                "               on dtl0.DefectID = DM.pRowID And dtl0.QRHdrID = '" & Trim(strQRID) & "' " & Replace(strWhere, "QRPOItemDtlID", "QRPOItemDtlRowId") & " " & _
                " Where 1=1 "
            If intDefectListType = 2 Then
                strQry &= " And DM.pRowID in (Select DAM.DefectID From DefectApplicableMatrix DAM " & _
                    "                               Where (DAM.DefectID = DM.pRowID And DAM.recEnable = 1) " & _
                    "                                   And DAM.CategoryID = '" & Trim(dtQRItemHdr.Rows(0).Item("ProdCatgID")) & "'  " & _
                    "	                                And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" & Trim(dtQRItemHdr.Rows(0).Item("ProdSubCatgID")) & "')  " & _
                    "	                                And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" & Trim(dtQRItemHdr.Rows(0).Item("ProdID")) & "') " & _
                    "                       )  "
                strQry &= " Order by DefectName, DefectCode "
            Else
                strQry &= " Order by DefectCode "
            End If
            ' ------------------------------------------------------------------

            ' ----- PO Enclosures ----------------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " SELECT DISTINCT ISNULL(E.pRowID,'') As pRowID, ISNULL(E.EnclType,'') as EnclType, POHdr.pRowID As ContextID,  " & _
                " ISNULL(sys.SubDescr,'') as EnclFileType, ISNULL(E.ImageName,'') As ImageName, ISNULL(E.Title,'') As Title,   " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(E.ImageExtn)),'') As FileIcon,  " & _
                " ISNULL(E.ImagePathID,'') As ImagePathID " & _
                " FROM Enclosures E   " & _
                " INNER JOIN POHdr on POHdr.pRowID = E.ContextID   " & _
                " INNER JOIN POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                " INNER JOIN POItemDtl on POItemDtl.PoItemHdrID = POItemHdr.pRowID  " & _
                " INNER JOIN QRPOItemDtl QRItem on QRItem.POItemDtlRowID = POItemDtl.pRowID  " & _
                " Left Join sysData22 sys on sys.GenID ='11' and sys.MainID = E.ContextType   " & _
                "    And sys.SubID = E.EnclType   " & _
                " WHERE  E.ContextType='51' AND QRItem.QRHdrID = '" & Trim(strQRID) & "'  " & _
                " And IsMandatory = 0  "
            ' ------------------------------------------------------------------

            ' ------ Item Enclosures -------------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                "  SELECT DISTINCT ISNULL(E.pRowID,'') As pRowID, Isnull(E.EnclType,'') as EnclType, POItemHdr.pRowID As ContextID, " & _
                " ISNULL(sys.SubDescr,'') as EnclFileType, ISNULL(E.ImageName,'') As ImageName, ISNULL(E.Title,'') As Title, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(E.ImageExtn)),'') As FileIcon, " & _
                " ISNULL(E.ImagePathID,'') As ImagePathID " & _
                " FROM Enclosures E   " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = E.ContextID   " & _
                " INNER JOIN POItemDtl on POItemDtl.PoItemHdrID = POItemHdr.pRowID  " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID  " & _
                " INNER JOIN QRPOItemDtl QRItem on QRItem.POItemDtlRowID = POItemDtl.pRowID  " & _
                " Left Join sysData22 sys on sys.GenID ='11' and sys.MainID = E.ContextType   " & _
                "    And sys.SubID = E.EnclType   " & _
                " WHERE  E.ContextType='52' AND QRItem.QRHdrID = '" & Trim(strQRID) & "'  " & _
                " And IsMandatory = 0  "
            ' ------------------------------------------------------------------

            ' ----- Tna Enclosures ---------------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " SELECT ISNULL(E.pRowID,'') As pRowID, Isnull(E.EnclType,'') as EnclType, POTnA.pRowID As ContextID, " & _
                "  ISNULL(sys.SubDescr,'') as EnclFileType, ISNULL(E.ImageName,'') As ImageName, ISNULL(E.Title,'') As Title,   " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(E.ImageExtn)),'') As FileIcon,  " & _
                " ISNULL(POTnA.ActivityID,'') As ActivityID, ISNULL(gd.MainDescr,'['+ISNULL(sysAct.MainDescr,'')+']') As ActivityDs, " & _
                " ISNULL(E.ImagePathID,'') As ImagePathID " & _
                " FROm  Enclosures E  " & _
                " INNER JOIN POTnA on POTnA.pRowID = E.ContextID  " & _
                " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = PoTnA.ActivityID  " & _
                " Left Join sysData22 sysAct on sysAct.GenID = '03' And sysAct.MainID = POTnA.ItemType  " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID   " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID    " & _
                " Inner JOIN QRPOItemDtl QRItem on QRItem.POItemDtlRowID = POItemDtl.pRowID " & _
                " Left Join sysData22 sys on sys.GenID ='11' and sys.MainID = E.ContextType       " & _
                " And sys.SubID = E.EnclType " & _
                " WHERE  E.ContextType='41' AND QRItem.QRHdrID = '" & Trim(strQRID) & "' " & _
                "  And IsMandatory = 0 And POTnA.recEnable = 1 "
            ' ------------------------------------------------------------------

            ' ------ Test Report -----------------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
               " SELECT Distinct PoTnA.pRowID As TnAID, ISNULL(POTnA.ActivityID,'') As ActivityID, ISNULL(gd.numVal3,0) As ActivityType, " & _
               " ISNULL(gd.MainDescr,'['+ISNULL(sys.MainDescr,'')+']') As ActivityDs, PoTnA.EstimatedDt, " & _
               " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExtendedDt, POItemDtl.EndDt as EndDt," & _
               " TestValidUpto = (Case When ISNULL(gd.numVal3,0) in (1,7) Then (Select Max(ValidUpto) From POTnATesting TR1  " & _
                "                   Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "                   Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "                   Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "                   Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "                   Where PO1.CustomerID = POHdr.CustomerID And TR1.TestStatus <> 1 " & _
                "                   " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                "                   And Dtl1.ItemID = POItemDtl.ItemID  And PoTnA1.ActivityID = PoTnA.ActivityID) " & _
                "               Else Convert(datetime,null) End),   " & _
                " EnclCount = ISNULL((Select Count(*) from Enclosures e1 Where e1.ContextType = '41' And e1.ContextID = POTnA.pRowID),0),   " & _
                " CommentCount = ISNULL((Select Count(pRowID) From Comment Where ContextID = POTnA.pRowID And ContextType = '41'),0)  " & _
                " From POTnA   " & _
                " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = PoTnA.ActivityID   " & _
                " Left Join sysData22 sys on sys.GenID = '03' And sys.MainID = POTnA.ItemType   " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID   " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID     " & _
                " Inner JOIN QRPOItemDtl QRItem on QRItem.POItemDtlRowID = POItemDtl.pRowID " & _
                " WHERE QRItem.QRHdrID = '" & Trim(strQRID) & "' And POTnA.recEnable = 1   " & _
                " Order by PoTnA.pRowID    "
            ' ------------------------------------------------------------------


            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 11 Then Return False
            dtQRItemDtl = DataSet.Tables(0)
            dtPkgApperance = DataSet.Tables(1)
            dtSamplePurpose = DataSet.Tables(2)
            dtOnSiteMeasurement = DataSet.Tables(3)
            dtItemMeasurement = DataSet.Tables(4)
            dtDigitalImage = DataSet.Tables(5)
            dtDefects = DataSet.Tables(6)
            dtEnclPO = DataSet.Tables(7)
            dtEnclPOItem = DataSet.Tables(8)
            dtEnclTnA = DataSet.Tables(9)
            dtTnADtl = DataSet.Tables(10)
            ' ********************************************************************************************

            Return True
        End Function
#End Region

#Region " Common Functions"
        Private Sub DisplayHTMLCombo(ByVal sObject As String, Optional ByVal sWidth As String = "100%", Optional ByVal sOnChange As String = "", Optional ByVal strFeedObjName As String = "")
            Dim strStyle As String
            If Trim(sOnChange) = "" Then
                sOnChange = "SetComboValueByStr(" & Chr(34) & "cbo" & sObject & "" & Chr(34) & "," & Chr(34) & "hd" & sObject & "" & Chr(34) & ")"
            End If
            Response.Write("<input type='hidden' name='hd" & sObject & "' id='hd" & sObject & "' value='" & Trim(dtQRItemDtl.Rows(0).Item(sObject)) & "' />")
            Response.Write("&nbsp;<select id='cbo" & sObject & "' name='cbo" & sObject & "' " _
                & " " & IIf(intMode > 0, " onchange='" & sOnChange & "'  ", " disabled ") & " " _
                & " class='InputBorder questext2' style='width:" & sWidth & ";'></select>&nbsp;")

            strStyle = "display:none;"
            If blnSampleSizeCode AndAlso Trim(strFeedObjName) <> "" AndAlso Trim(dtQRItemDtl.Rows(0).Item(sObject)) = "" AndAlso Val(dtQRItemDtl.Rows(0).Item(strFeedObjName)) > 0 Then strStyle = ""
            DisplayHTMLText(strFeedObjName, 10, "40px", 0, , , strStyle)

        End Sub
        Private Sub DisplayHTMLText(ByVal sObject As String, ByVal iMax As Integer, Optional ByVal sWidth As String = "100%", Optional ByVal iPrecision As Integer = -1, Optional ByVal bReadOnly As Boolean = False, Optional ByVal sOnChange As String = "", Optional ByVal sStyle As String = "")
            Dim sValue, sBlur As String

            If iPrecision >= 0 Then
                sBlur = "onblur='" & IIf(iPrecision > 0, "checkNumeric(this,0)", "checkInteger(this,0)") & "' "
                sValue = "0" & IIf(iPrecision > 0, "." & Replace(Space(iPrecision), " ", "#"), "")
                If Trim(sObject) = "" OrElse IsDBNull(dtQRItemDtl.Rows(0).Item(sObject)) Then
                    sValue = "NA"
                Else : sValue = Format(Val(dtQRItemDtl.Rows(0).Item(sObject)), sValue)
                End If
            Else
                sBlur = ""
                If Trim(sObject) = "" OrElse IsDBNull(dtQRItemDtl.Rows(0).Item(sObject)) Then
                    sValue = "NA"
                Else : sValue = Replace(Trim(dtQRItemDtl.Rows(0).Item(sObject)), "'", "&#39;")
                End If
            End If
            If Trim(sOnChange) = "" Then sOnChange = sBlur
            sStyle &= ";width:" & sWidth & "" : If iPrecision >= 0 Then sStyle &= ";Text-Align:right"
            Response.Write("<input type='text' id='txt" & sObject & "' name='txt" & sObject & "' maxlength='" & iMax & "' " _
                & " value='" & sValue & "' " & IIf(intMode > 0 And Not bReadOnly, " " & sOnChange & " ", " readOnly ") & " " _
                & " class='" & IIf(intMode > 0 And Not bReadOnly, " InputBorder ", " InputNoBorder ") & " questext2' " _
                & " style='" & sStyle & "' />")
        End Sub
#End Region

#Region " Display QR Hdr "
        Public Sub DisplayQRHdr()
            Dim strValue As String

            Response.Write(" <table cellpadding='1' cellspacing='0' width='100%' border='0'>")
            ' ---- -Customer, Inspection date , & inspection level ----------------------
            Response.Write("<tr>")
            Response.Write(" <td width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle' nowrap>&nbsp;")
            Response.Write(IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "Company", "Customer"))
            Response.Write("</td>")
            Response.Write(" <td  width='28%'class='BorderRight BorderBottom'>&nbsp; ")

            If Val(dtHdr.Rows(0).Item("POType")) > 50 Then
                Response.Write(dtHdr.Rows(0).Item("CompanyName"))
            Else
                Response.Write(dtHdr.Rows(0).Item("Customer"))
            End If

            Response.Write("</td> ")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;Date&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom'>&nbsp;")
            Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")))
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;Inspection Level&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom' >&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("InspectionLevelDescr"))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' ----- Vendor , Vendor Address, & PO-QA Status -----------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle' nowrap>&nbsp;")
            Response.Write(IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30, "Company", "Vendor"))
            Response.Write("</td>")
            Response.Write("<td  width='38%'class='BorderRight BorderBottom'>&nbsp;")
            If Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30 Then
                Response.Write(dtHdr.Rows(0).Item("CompanyName"))
            Else
                Response.Write(dtHdr.Rows(0).Item("Vendor"))
            End If
            Response.Write("</td> ")
            Response.Write("<td width='2%' class='BorderRight BorderBottom' valign='middle' nowrap>&nbsp;Location&nbsp;</td>")
            Response.Write("<td  width='38%'class='BorderRight BorderBottom'>&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("VendorAddress"))
            Response.Write("</td>")
            Response.Write("<td width='2%' class='BorderRight BorderBottom' valign='middle' nowrap>&nbsp;PO-QA Status&nbsp;</td>")
            Response.Write("<td  width='28%'class='BorderRight BorderBottom'>&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("POQAStatus"))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' ----- QR, Activity, &  Status ---------------------------------------------
            Response.Write(" <tr>")
            Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle'>&nbsp;QR&nbsp;</td> ")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("QR"))
            Response.Write("</td>")
            Response.Write("  <td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;Activity&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("Activity"))
            Response.Write("</td>")
            Response.Write(" <td width='2%' class='BorderRight BorderBottom'  nowrap valign='middle'>&nbsp;Status&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom' >&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("StatusDescr"))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' ----- PO No., Item Ref, & Target Date -------------------------------------
            Response.Write(" <tr>")

            ' PO No.
            If (intInspectionMode < 2) Then
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle'>&nbsp;PO Ref&nbsp;</td>")
                Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("POID")) & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='AncHomePage'>")
                strValue = dtQRItemHdr.Rows(0).Item("BuyerPONo") : If Trim(strValue) = "" Then strValue = dtQRItemHdr.Rows(0).Item("PONo")
                Response.Write(strValue & "</a>&nbsp;")
                strValue = IIf(Val(dtQRItemHdr.Rows(0).Item("POStatus")) = 65, "Closed", IIf(Val(dtQRItemHdr.Rows(0).Item("POStatus")) = 50, "Cancel", IIf(Val(dtQRItemHdr.Rows(0).Item("POStatus")) = 70, "Approved", IIf(Val(dtQRItemHdr.Rows(0).Item("POStatus")) = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending to Approve", "")))))
                If Trim(strValue) <> "" Then
                    Response.Write("&nbsp;<sup>" & strValue & "</sup>&nbsp;")
                End If
                Response.Write("</td>")
            End If

            Response.Write("  <td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;Item Ref&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' colspan = '" & IIf(intInspectionMode < 2, 1, 3) & "'>&nbsp;")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("POID")) & Chr(34) & ", " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("POItemHdrID")) & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='AncHomePage'>")
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strValue = dtQRItemHdr.Rows(0).Item("CustomerItemRef") : If Trim(strValue) = "" Then strValue = Trim(dtQRItemHdr.Rows(0).Item("ItemNo"))
            Else
                strValue = dtQRItemHdr.Rows(0).Item("CustomerItemRef") : If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(Trim(dtQRItemHdr.Rows(0).Item("ItemNo")), 2)
            End If
            If Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl")) <> "" Then strValue &= " - " & Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl"))
            Response.Write(strValue & "</a>&nbsp;")
            strValue = IIf(Val(dtQRItemHdr.Rows(0).Item("ItemStatus")) = 65, "Closed", IIf(Val(dtQRItemHdr.Rows(0).Item("ItemStatus")) = 50, "Cancel", IIf(Val(dtQRItemHdr.Rows(0).Item("ItemStatus")) = 70, "Approved", IIf(Val(dtQRItemHdr.Rows(0).Item("ItemStatus")) = 20, "On Hold", ""))))
            If Trim(strValue) <> "" Then
                Response.Write("&nbsp;<sup>" & strValue & "</sup>&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write(" <td width='2%' class='BorderRight BorderBottom'  nowrap valign='middle'>&nbsp;Target Date&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom' >&nbsp;")
            If Trim(dtQRItemHdr.Rows(0).Item("POItemDtlID")) <> "" Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "PTNA" & Chr(34) & ", " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("POItemDtlID")) & Chr(34) & ", " & Chr(34) & "301016000" & Chr(34) & ")' class='AncHomePage'>")
            strValue = CommonFxn.DateCheck.DateToString(dtQRItemHdr.Rows(0).Item("EstimatedDt"))
            Response.Write(strValue & "</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -------- Arrival Time, Inspection Start Time, Complete Time ---------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~11")) > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle'>&nbsp;Arrival Time&nbsp;</td> ")
                Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
                Response.Write(Replace(Trim(dtQRItemHdr.Rows(0).Item("ArrivalTime")), "'", "&#39;"))
                Response.Write("</td>")
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;Start Time&nbsp;</td>")
                Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
                Response.Write(Replace(Trim(dtQRItemHdr.Rows(0).Item("InspStartTime")), "'", "&#39;"))
                Response.Write("</td>")
                Response.Write("<td width='2%' class='BorderRight BorderBottom'  nowrap valign='middle'>&nbsp;Complete Time&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom' >&nbsp;")
                Response.Write(Replace(Trim(dtQRItemHdr.Rows(0).Item("CompleteTime")), "'", "&#39;"))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------
            '            "       POItemHdr.POID, ISNULL(POHdr.IIPONo,'') As PONo, ISNULL(POHdr.BuyerPONo,'') As BuyerPONo, " & _
            '"       Convert(int,POHdr.Status) As POStatus, " & _
            '"       POItemDtl.POItemHdrID, POItemHdr.Status as ItemStatus, " & _
            '"       ISNULL(POTnA.pRowID,'') As POTnARowID, POTnA.EstimatedDt, " & _

            Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>	")
            Response.Write("<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Display Quantity Details "
        Public Sub DisplayQRItemDetails_QuantityDetails()
            If intInspectionMode < 2 AndAlso Not blnShipToBreakUP AndAlso Not blnSizeBreakUP Then
                DisplayQRItemDetails_QuantityDetailsWithOutSizeShipWise()
            Else
                DisplayQRItemDetails_QuantityDetailsWithSizeShipWise()
            End If
        End Sub

        Public Sub DisplayQRItemDetails_QuantityDetailsWithOutSizeShipWise()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_QtyDetails")
            Dim strStyle, strPallet, strMaster, strInner As String
            Dim dblVal As Double
            strPallet = "" : strMaster = "" : strInner = ""
            If IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_SpecificationQty")) OrElse Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_SpecificationQty")) <= 0 Then strPallet = "style='display:none'"
            If IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_SpecificationQty")) OrElse Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_SpecificationQty")) <= 0 Then strMaster = "style='display:none'"
            If IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_SpecificationQty")) OrElse Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_SpecificationQty")) <= 0 Then strInner = "style='display:none'"

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_QtyDetails' id='exHdrQRItemDetails_QtyDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Collapse Icon -----------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_QtyDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_QtyDetails' id='exImgQRItemDetails_QtyDetails' />")
            Response.Write("</td>")
            ' ------------------------------------------------------------

            ' ---- Caption -----------------------------------------------
            Response.Write("<td nowrap colspan='5' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_QtyDetails' name='anctblQRItemDetails_QtyDetails' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_QtyDetails" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Item and Quantity Details")
            Response.Write("</a>")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_QtyDetails' name='exQRItemDetails_QtyDetails' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("RESULT</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_QtyDetails' name='exQRItemDetails_QtyDetails' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("Overall_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top & Close -------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_QtyDetails" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ***************** Quantity Details ******************************************************************
            Response.Write("<tr height='24'  name='exQRItemDetails_QtyDetails' id='exQRItemDetails_QtyDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' class='silver BorderLeftSilver BorderRightSilver BorderTopSilver'>")

            Response.Write("<table width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")
            Response.Write("<td nowrap width='20%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>&nbsp;&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold' " & strPallet & ">&nbsp;Pallet&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'" & strMaster & ">&nbsp;Master&nbsp;</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'" & strMaster & ">&nbsp;%age&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'" & strInner & ">&nbsp;Inner&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>&nbsp;Unit&nbsp;</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>&nbsp;%age&nbsp;</td>")

            If Trim(dtQRItemDtl.Rows(0).Item("DefaultImageName")) <> "" Then
                strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\" & Trim(dtQRItemDtl.Rows(0).Item("DefaultImageName"))
                strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                    & "?ImageName=" & Replace(strQry, "\", "\\")
                strQry &= "&Width=180&Height=100"

                Response.Write("<td nowrap width='28%' rowspan='8' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>")
                Response.Write(" <img id='ImgDefaultImageName' name='ImgDefaultImageName' src='" & strQry & "' alt='' style='margin-top: 2px; cursor: pointer'/>")
                Response.Write("</td>")
            End If

            Response.Write("</tr>")
            ' -----------------------------------------------------------------
            ' ================= Order Quantity ======================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;Order Quantity&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">")
            DisplayHTMLText("Qty_Pallet_Order_Qty", 14, "90px", 0, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">")
            DisplayHTMLText("Qty_Master_Order_Qty", 14, "90px", 0, True)
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">")
            DisplayHTMLText("Qty_Inner_Order_Qty", 14, "90px", 0, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Order_Qty", 14, "90px", 0, True)
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Inspected-Till-Date =================================================
            If Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Inspected_Qty")) > 0 Then
                Response.Write("<tr height='24' class='white'>")
                Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;Units Inspected-Till-Date&nbsp;</td>")

                ' ---- Pallet -------------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
                ' -------------------------------------------------------------

                ' ---- Master -------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

                Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
                ' -------------------------------------------------------------

                ' ---- Inner --------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
                ' -------------------------------------------------------------

                ' ---- Units --------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
                DisplayHTMLText("Qty_Unit_Inspected_Qty", 14, "90px", 0, True)
                Response.Write("</td>")

                Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;</td>")
                ' -------------------------------------------------------------
                Response.Write("</tr>")
            End If
            ' =======================================================================================

            ' ================= Packed Quantity =====================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;Packed Quantity&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;")
            DisplayHTMLText("Qty_Pallet_Packed_Qty", 14, "90px", 0)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;")
            DisplayHTMLText("Qty_Master_Packed_Qty", 14, "90px", 0, False, _
                "onblur='computePage(" & Chr(34) & "txtQty_Master_Order_Qty" & Chr(34) & "," & Chr(34) & "txtQty_Master_Packed_Qty" & Chr(34) & "," & Chr(34) & "txtQty_Master_Packed_Page" & Chr(34) & ")'", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;")
            DisplayHTMLText("Qty_Master_Packed_Page", 8, "70px", 2, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;")
            DisplayHTMLText("Qty_Inner_Packed_Qty", 14, "90px", 0)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Packed_Qty", 14, "90px", 0, False, "onchange='OnChange_OfferedQty()'")
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Packed_Page", 8, "70px", 2, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Finished Unit Yet To Pack ===========================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;Finished Unit Yet To Pack&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Unpacked_Qty", 14, "90px", 0, False, "onchange='OnChange_OfferedQty()'")
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Unpacked_Page", 8, "70px", 2, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Unfinished Units ====================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;Unfinished Units&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Unfinished_Qty", 14, "90px", 0, False, "onchange='OnChange_OfferedQty()'")
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Unfinished_Page", 8, "70px", 2, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Offered Quantity ====================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;Offered Quantity&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Packed_Qty")) + Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unpacked_Qty")) _
                    + Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unfinished_Qty"))
            strStyle = IIf(dblVal <> Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Offered_Qty")), "border-Color:red", "borderColor:silver")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Offered_Qty", 14, "90px", 0, blnSizeBreakUP Or blnShipToBreakUP, "onchange='OnChange_OfferedQty()'", strStyle)
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Offered_Page", 8, "70px", 2, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Accepted Quantity ===================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;Accepted Quantity&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Order_Qty")) - Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Inspected_Qty")) - Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Accepted_Qty"))
            strStyle = IIf(dblVal < 0, "border-Color:red", "borderColor:silver")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Accepted_Qty", 14, "90px", 0, blnSizeBreakUP Or blnShipToBreakUP, "onchange='OnChange_AcceptedQty()'", strStyle)
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_Accepted_Page", 8, "70px", 2, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= PO Short Quantity ===================================================
            Response.Write("<tr height='24' class='white' id='trQtyDetail_POShort_Qty' name='trQtyDetail_POShort_Qty' style='display:" & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_POShort_Qty")) > 0, "", "none") & ";'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("&nbsp;PO Short Quantity&nbsp;")
            Response.Write("<br /><input type='checkbox' id='chkFurtherInspection' name='chkFurtherInspection' value='1' " _
                & "     " & IIf(Val(dtQRItemHdr.Rows(0).Item("FurtherInspectionReqd")) > 0, "checked", "") & " " & IIf(intMode > 0, "", " disabled ") & " />" _
                & "&nbsp;" & IIf(intMode > 0 Or False, "<a class='questext' href='javasript:SetCheckBox(GetValueObj(" & Chr(34) & "chkFurtherInspection" & Chr(34) & "),0)'>", "") & "" _
                & "Further Inspection Required</a>&nbsp;")
            Response.Write("</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='26%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;")
            Response.Write("&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_POShort_Qty", 14, "90px", 0, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_POShort_Page", 8, "70px", 2, True, "", "")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            Response.Write("</table>")
            Response.Write("</td></tr>")
            ' *****************************************************************************************************

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_QtyDetails' name = 'exQRItemDetails_QtyDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;Remarks&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_QtyDetails' name = 'exQRItemDetails_QtyDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtQty_Remark' name='txtQty_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemDtl.Rows(0).Item("Qty_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Public Sub DisplayQRItemDetails_QuantityDetailsWithSizeShipWise()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_QtyDetails")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_QtyDetails' id='exHdrQRItemDetails_QtyDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")

            ' ---- Collapse Icon -----------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_QtyDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_QtyDetails' id='exImgQRItemDetails_QtyDetails' />")
            Response.Write("</td>")
            ' ------------------------------------------------------------

            ' ---- Caption -----------------------------------------------
            Response.Write("<td nowrap colspan='5' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_QtyDetails' name='anctblQRItemDetails_QtyDetails' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_QtyDetails" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Item and Quantity Details")
            Response.Write("</a>")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_QtyDetails' name='exQRItemDetails_QtyDetails' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("RESULT</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_QtyDetails' name='exQRItemDetails_QtyDetails' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("Overall_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top & Close -------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_QtyDetails" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================


            ' ***************** Quantity Details ******************************************************************
            Response.Write("<tr height='24'  name='exQRItemDetails_QtyDetails' id='exQRItemDetails_QtyDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='" & IIf(Trim(dtQRItemDtl.Rows(0).Item("DefaultImageName")) <> "", 6, 10) & "' class='BorderLeftSilver BorderRightSilver BorderTopSilver'>")
            DisplayPOItemDetails()
            Response.Write("&nbsp;</td>")

            If Trim(dtQRItemDtl.Rows(0).Item("DefaultImageName")) <> "" Then
                strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\" & Trim(dtQRItemDtl.Rows(0).Item("DefaultImageName"))
                strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                    & "?ImageName=" & Replace(strQry, "\", "\\")
                strQry &= "&Width=180&Height=100"
                Response.Write("<td nowrap width='1%' colspan = '4' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(" <img id='ImgDefaultImageName' name='ImgDefaultImageName' src='" & strQry & "' alt='' style='margin-top: 2px; cursor: pointer'/>")
                Response.Write("</td>")
            End If

            Response.Write("</tr>")
            ' *****************************************************************************************************

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_QtyDetails' name = 'exQRItemDetails_QtyDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
            Response.Write("&nbsp;Remarks&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_QtyDetails' name = 'exQRItemDetails_QtyDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtQty_Remark' name='txtQty_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemDtl.Rows(0).Item("Qty_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Sub DisplayPOItemDetails()
            If dtQRItemHdr Is Nothing OrElse dtQRItemHdr.Rows.Count < 1 Then Exit Sub

            Dim intSzLoop, intShpLoop, intPOLoop, intShpVal, intSzVal, intTable, intTotalColumn, intRowSpan As Integer
            Dim strSize, strShip, strItem, strFilter, strValue, strValue1 As String
            Dim dblOrderQty, dblInspectedQty, dblAvailQty, dblAcceptQty As Double
            Dim dblTOrderQty, dblTInspectedQty, dblTAvailQty, dblTAcceptQty As Double
            Dim blnShowRetailPrice As Boolean

            intSzLoop = 0 : intShpLoop = 0 : intPOLoop = 0 : intShpVal = 0 : intSzVal = 0 : intTable = 0 : intRowSpan = 0 : intTotalColumn = 0
            dtShip = Nothing : dtSize = Nothing : blnShowRetailPrice = False

            strFilter = "" : strValue = "" : strValue1 = ""
            ' ====== Load Size, Port & Port + Size wize ============================================

            ' ------ PO Size Wise ----------------------------------------------
            If Not blnShipToBreakUP AndAlso blnSizeBreakUP Then
                strQry = " SELECT v.POID, v.SizeID, v.SizeGroupDescr, Sum(v.OrderQty) As OrderQty, Sum(v.AvailableQty) as AvailableQty, " & _
                    " SUM(v.AcceptedQty) as AcceptedQty, Sum(v.EarlierInspected) As EarlierInspected " & _
                    " FROM( " & _
                    " SELECT POHdr.pRowID As POID, POSz.SizeID as SizeID, gdSz.SizeGroupDescr,  " & _
                    " (POSz.OrderQty * POItemDtl.QtySet) As OrderQty, " & _
                    " QRSz.AvailableQty As AvailableQty, QRSz.AcceptedQty As AcceptedQty,   " & _
                    " ISNULL((SELECT SUM(Case   " & _
                    " 				When QRH.Status in ('00','10') Then POS.OrderQty    " & _
                    "				When QRH.Status in ('40','45','50') Then QRS.AcceptedQty Else QRS.AvailableQty End) As EarlierInspected    " & _
                    "				FROM QRPOItemDtl QRP   " & _
                    " 				INNER JOIN QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID And QRH.ActivityID = QRHdr.ActivityID   " & _
                    " 					And QRH.Status in ('00','10','30','40','45','50')  " & _
                    "				INNER JOIN QRPOItemSizeDtl QRS on QRS.QRPOItemDtlID = QRP.pRowID  " & _
                    " 				INNER JOIN POItemDtl QRPO on QRPO.pRowID = QRP.POItemDtlRowID  " & _
                    " 				INNER JOIN POItemHdrSizeDtl POS on POS.POItemHdrID = QRPO.POItemHdrID And POS.SizeID = QRS.SizeID  " & _
                    " 				WHERE QRP.POItemDtlRowID = QRItem.POItemDtlRowID   " & _
                    "				And QRP.QRHdrID <> QRItem.QRHdrID),0) as EarlierInspected    " & _
                    " FROM QRPOItemDtl QRItem   " & _
                    " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID  " & _
                    " Inner Join QRPOItemSizeDtl QRSz on QRSz.QRPOItemDtlID = QRItem.pRowID  " & _
                    " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID   " & _
                    " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                    " INNER JOIN POItemHdrSizeDtl POSz on  POSz.PoItemHdrID = POItemHdr.pRowID  " & _
                    " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID   " & _
                    " INNER JOIN GenSizeGroupMst gdSz On gdSz.pRowID = POSz.SizeID " & _
                    " WHERE QRItem.QRHdrID = '" & Trim(strQRID) & "' "

                If Trim(strQRPOItemDtlID) <> "" Then
                    strQry &= " AND QRItem.pRowID = '" & Trim(strQRPOItemDtlID) & "' "
                Else : strQry &= " AND POItemDtl.ItemID = '" & Trim(strItemID) & "' AND ISNULL(POItemDtl.ColorID,'')  = '" & Trim(strColorID) & "' "
                End If

                strQry &= " ) v " & _
                    " GROUP BY v.POID, v.SizeID, v.SizeGroupDescr " & _
                    " ORDER BY v.POID,v.SizeGroupDescr "
                DataSet = CommonFxn.GetData(strQry)
                If Not IsNothing(DataSet) AndAlso DataSet.Tables.Count > 1 Then
                    dtSize = DataSet.Tables(0)
                End If
                intTable = 1
            ElseIf blnShipToBreakUP AndAlso Not blnSizeBreakUP Then
                strQry = "SELECT v.POID, v.ShipToID, v.ShipToDescr, Sum(v.OrderQty) As OrderQty, Sum(v.AvailableQty) as AvailableQty, " & _
                    " SUM(v.AcceptedQty) as AcceptedQty, Sum(v.EarlierInspected) As EarlierInspected  " & _
                    " FROM( " & _
                    " SELECT POHdr.pRowID As POID, POShp.ShipToID,  " & _
                    " ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End), " & _
                    " (POShp.OrderQty * POItemDtl.QtySet) As OrderQty, QRShp.AvailableQty, QRShp.AcceptedQty,	 " & _
                    " ISNULL((SELECT SUM(Case When QRH.Status in ('00', '10') Then POHS.OrderQty   " & _
                    " 		When QRH.Status in ('40','45','50') Then QRS.AcceptedQty   " & _
                    " 		Else QRS.AvailableQty End) As EarlierInspected   " & _
                    " 		FROM QRPOItemDtl QRP   " & _
                    " 		INNER JOIN QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID And QRH.ActivityID = QRHdr.ActivityID   " & _
                    "			 	And QRH.Status in ('00','10','30','40','45','50')  " & _
                    " 		INNER JOIN QRPOItemShipToDtl QRS on QRS.QRPOItemDtlID = QRP.pRowID  " & _
                    " 		INNER JOIN POItemDtl QRPO on QRPO.pRowID = QRP.POItemDtlRowID  " & _
                    " 		INNER JOIN POItemHdrShipToDtl POHS on POHS.POItemHdrID = QRPO.POItemHdrID And POHS.ShipToID = QRS.ShipToID   " & _
                    " 		WHERE QRP.POItemDtlRowID = QRItem.POItemDtlRowID   " & _
                    "				AND QRP.QRHdrID <> QRItem.QRHdrID),0) as EarlierInspected   " & _
                    " 		FROM QRPOItemDtl QRItem   " & _
                    " 		INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID   " & _
                    " 		INNER JOIN QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRItem.pRowID " & _
                    " 		INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID  " & _
                    " 		INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID  " & _
                    " 		INNER JOIN POItemHdrShipToDtl POShp on  POShp.PoItemHdrID = POItemHdr.pRowID  " & _
                    " 		INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " 		INNER JOIN AssoAddress gdShp On gdShp.pRowID = POShp.ShipToID   " & _
                    " WHERE QRItem.QRHdrID = '" & Trim(strQRID) & "' "

                If Trim(strQRPOItemDtlID) <> "" Then
                    strQry &= " AND QRItem.pRowID = '" & Trim(strQRPOItemDtlID) & "' "
                Else : strQry &= " AND POItemDtl.ItemID = '" & Trim(strItemID) & "' AND ISNULL(POItemDtl.ColorID,'')  = '" & Trim(strColorID) & "' "
                End If

                strQry &= " ) v  " & _
                    "  GROUP BY v.POID, v.ShipToID, v.ShipToDescr " & _
                    "  ORDER BY v.POID, v.ShipToDescr "

                DataSet = CommonFxn.GetData(strQry)
                If Not IsNothing(DataSet) Then
                    dtShip = DataSet.Tables(0)
                End If
                intTable = 2
            ElseIf blnShipToBreakUP AndAlso blnSizeBreakUP Then
                strQry = " SELECT v.POID, v.ShipToID, v.ShipToDescr, v.SizeID,v.SizeGroupDescr, Sum(v.OrderQty) As OrderQty, " & _
                    " Sum(v.AvailableQty) as AvailableQty, SUM(v.AcceptedQty) as AcceptedQty, Sum(v.EarlierInspected) As EarlierInspected  " & _
                    " FROM(  " & _
                    " SELECT POHdr.pRowID As POID, POShpSz.ShipToID,  " & _
                    " ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End),  " & _
                    " POSz.ItemSizeID as SizeID, gdSz.SizeGroupDescr, (POShpSz.OrderQty * POItemDtl.QtySet) As OrderQty, " & _
                    " QRShpSz.AvailableQty, QRShpSz.AcceptedQty,	 " & _
                    " ISNULL((SELECT SUM(Case When QRH.Status in ('00', '10') Then POHSS.OrderQty   " & _
                    " 		When QRH.Status in ('40','45','50') Then QRSS.AcceptedQty   " & _
                    " 		Else QRSS.AvailableQty End) As EarlierInspected   " & _
                    " 		FROM QRPOItemDtl QRP   " & _
                    " 		INNER JOIN QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID And QRH.ActivityID = QRHdr.ActivityID   " & _
                    " 				And QRH.Status in ('00','10','30','40','45','50')  " & _
                    " 		INNER JOIN QRPOItemShipToSizeDtl QRSS on QRSS.QRPOItemDtlID = QRP.pRowID  " & _
                    " 		INNER JOIN POItemDtl QRPO on QRPO.pRowID = QRP.POItemDtlRowID  " & _
                    " 		INNER JOIN POItemHdrShipToSizeDtl POHSS on POHSS.POItemHdrID = QRPO.POItemHdrID And POHSS.ShipToID = QRSS.ShipToID  And POHSS.SizeID = QRSS.SizeID  " & _
                    " 		WHERE QRP.POItemDtlRowID = QRItem.POItemDtlRowID   " & _
                    " 				AND QRP.QRHdrID <> QRItem.QRHdrID),0) as EarlierInspected " & _
                    " 		FROM QRPOItemDtl QRItem   " & _
                    " 		INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID   " & _
                    " 		INNER JOIN QRPOItemShipToSizeDtl QRShpSz on QRShpSz.QRPOItemDtlID = QRItem.pRowID " & _
                    " 		INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID  " & _
                    " 		INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID  " & _
                    " 		INNER JOIN POItemHdrShipToSizeDtl POShpSz on  POShpSz.POItemHdrID = POItemHdr.pRowID  " & _
                    " 		INNER JOIN POItemDtlSizeDtl POSz On POSz.POItemHdrID = POShpSz.POItemHdrID And POSz.POItemDtlID = POItemDtl.pRowID And POSz.SetSizeID = POShpSz.SizeID " & _
                    " 		INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " 		Inner Join AssoAddress gdShp On gdShp.pRowID = POShpSz.ShipToID  " & _
                    " 		Inner Join GenSizeGroupMst gdSz On gdSz.pRowID = POSz.ItemSizeID " & _
                    " WHERE QRItem.QRHdrID = '" & Trim(strQRID) & "' "

                If Trim(strQRPOItemDtlID) <> "" Then
                    strQry &= " AND QRItem.pRowID = '" & Trim(strQRPOItemDtlID) & "' "
                Else : strQry &= " AND POItemDtl.ItemID = '" & Trim(strItemID) & "' AND ISNULL(POItemDtl.ColorID,'')  = '" & Trim(strColorID) & "' "
                End If

                strQry &= "  ) v  " & _
                    "  GROUP BY v.POID, v.ShipToID, v.ShipToDescr, v.SizeID, v.SizeGroupDescr " & _
                    "  ORDER BY v.POID, v.ShipToDescr, v.SizeGroupDescr "

                strQry &= "     " & Chr(253) & "        " & _
                    " SELECT gSize.pRowID As SizeID, gSize.SizeGroupDescr " & _
                    " From GenSizeGroupMst gSize " & _
                    " Inner Join ItemMst itm on itm.SizeGroupID = gSize.GenRowID  " & _
                    " Where itm.pRowId = '" & dtQRItemHdr.Rows(0).Item("ItemID") & "' " & _
                    " Order by gSize.SeqNo "

                DataSet = CommonFxn.GetData(strQry)
                If Not IsNothing(DataSet) AndAlso DataSet.Tables.Count > 1 Then
                    dtShip = DataSet.Tables(0)
                    dtSize = DataSet.Tables(1)
                End If
                intTable = 3
            End If
            ' ------------------------------------------------------------------

            ' -- Set Values ----------------------------------------------------
            If ((dtShip Is Nothing OrElse dtShip.Rows.Count < 1) AndAlso (dtSize Is Nothing OrElse dtSize.Rows.Count < 1)) Then intTable = 0
            strSize = "" : strShip = "" : strItem = ""
            blnShowRetailPrice = dtQRItemHdr.Select("ISNULL(RetailPrice,0) > 0").Length > 0
            intTotalColumn = IIf(intInspectionMode > 1, 1, 0) + IIf(blnShowRetailPrice, 1, 0) + 4

            ' ------------------------------------------------------------------

            ' -- Putting Heading -----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            If intTable > 0 Then
                If Not IsNothing(dtShip) AndAlso dtShip.Rows.Count > 0 Then
                    intShpVal = dtShip.Rows.Count - 1
                Else : intShpVal = 0
                End If
                For intShpLoop = 0 To intShpVal
                    If Not IsNothing(dtShip) AndAlso intShpLoop < dtShip.Rows.Count Then
                        intSzVal = 4
                        If Not IsNothing(dtSize) AndAlso dtSize.Rows.Count > 0 Then intSzVal = (dtSize.Rows.Count * 4)
                        strShip &= "<td width='4%' colspan='" & intSzVal & "' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightSilver'>"
                        strShip &= Trim(dtShip.Rows(intShpLoop).Item("ShipToDescr"))
                        strShip &= "</td>"
                    End If

                    intSzVal = 0
                    If Not IsNothing(dtSize) AndAlso dtSize.Rows.Count > 0 Then intSzVal = dtSize.Rows.Count - 1

                    For intSzLoop = 0 To intSzVal
                        If Not IsNothing(dtSize) AndAlso intSzLoop < dtSize.Rows.Count Then
                            strSize &= "<td width='4%' colspan='4' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightSilver'>"
                            strSize &= Trim(dtSize.Rows(intSzLoop).Item("SizeGroupDescr"))
                            strSize &= "</td>"
                        End If
                        strItem &= "<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall " & IIf((Trim(strShip) <> "" OrElse Trim(strSize) <> ""), "BorderTopWhite", "") & " BorderBottom BorderRightWhite'>Order<br />Quantity</td>"
                        strItem &= "<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall " & IIf((Trim(strShip) <> "" OrElse Trim(strSize) <> ""), "BorderTopWhite", "") & " BorderBottom BorderRightWhite'>Inspected<br />Till Date</td>"
                        strItem &= "<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall " & IIf((Trim(strShip) <> "" OrElse Trim(strSize) <> ""), "BorderTopWhite", "") & " BorderBottom BorderRightWhite'>Available<br />Quantity</td>"
                        strItem &= "<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall " & IIf((Trim(strShip) <> "" OrElse Trim(strSize) <> ""), "BorderTopWhite", "") & " BorderBottom BorderRightSilver'>Accepted<br />Quantity</td>"
                        intTotalColumn += 4
                    Next
                Next
            End If

            intRowSpan = IIf(Trim(strShip) <> "", 1, 0) + IIf(Trim(strSize) <> "", 1, 0) + 1
            Response.Write("<tr>")
            If intInspectionMode > 1 Then Response.Write("<td width='1%' rowspan='" & intRowSpan & "' nowrap valign='middle' align='center' class='silver bold XXSmall BorderBottom BorderRightSilver'>&nbsp;PO Ref&nbsp;</td>")
            If blnShowRetailPrice Then Response.Write("<td width='1%' rowspan='" & intRowSpan & "' nowrap valign='middle' align='center' class='silver bold XXSmall BorderBottom BorderRightSilver'>&nbsp;Retail<br/>Price&nbsp;</td>")

            If intTable > 0 AndAlso intRowSpan > 1 Then
                If Trim(strShip) <> "" Then
                    strShip &= "<td width='1%' rowspan='" & intRowSpan - 1 & "' colspan = '4' nowrap valign='middle' align='center' class='silver bold XXSmall BorderBottom'>&nbsp;Total&nbsp;</td>"
                Else : strSize &= "<td width='1%' rowspan='" & intRowSpan - 1 & "' colspan = '4' nowrap valign='middle' align='center' class='silver bold XXSmall BorderBottom'>&nbsp;Total&nbsp;</td>"
                End If
            End If

            strItem &= "<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderTopWhite BorderBottom BorderRightWhite'>" & IIf(intTable > 0 AndAlso intRowSpan < 2, "Total ", "") & "Order<br />Quantity</td>"
            strItem &= "<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderTopWhite BorderBottom BorderRightWhite'>" & IIf(intTable > 0 AndAlso intRowSpan < 2, "Total ", "") & "Inspected<br />Till Date</td>"
            strItem &= "<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderTopWhite BorderBottom BorderRightWhite'>" & IIf(intTable > 0 AndAlso intRowSpan < 2, "Total ", "") & "Available<br />Quantity</td>"
            strItem &= "<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderTopWhite BorderBottom'>" & IIf(intTable > 0 AndAlso intRowSpan < 2, "Total ", "") & "Accepted<br />Quantity</td>"

            If Trim(strShip) <> "" Then Response.Write(strShip & "</tr><tr>")
            If Trim(strSize) <> "" Then Response.Write(strSize & "</tr><tr>")
            If Trim(strItem) <> "" Then Response.Write(strItem & "</tr>")
            ' ------------------------------------------------------

            ' ---- Put Data ----------------------------------------
            dblGTOrderQty = 0 : dblGTInspectedQty = 0 : dblGTAvailQty = 0 : dblGTAcceptQty = 0
            While (intPOLoop < dtQRItemHdr.Rows.Count)
                dblTOrderQty = 0 : dblTInspectedQty = 0 : dblTAvailQty = 0 : dblTAcceptQty = 0
                Response.Write("<tr class = 'White'>")
                'Po No
                If intInspectionMode > 1 Then
                    Response.Write("<td width='1%' nowrap valign='middle' align='left' class='BorderBottom BorderRightSilver'>&nbsp;")
                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='AncHomePage'>")
                    strValue = dtQRItemHdr.Rows(intPOLoop).Item("BuyerPONo") : If Trim(strValue) = "" Then strValue = dtQRItemHdr.Rows(intPOLoop).Item("PONo")
                    Response.Write(strValue & "</a>&nbsp;")
                    strValue = IIf(Val(dtQRItemHdr.Rows(intPOLoop).Item("POStatus")) = 65, "Closed", IIf(Val(dtQRItemHdr.Rows(intPOLoop).Item("POStatus")) = 50, "Cancel", IIf(Val(dtQRItemHdr.Rows(intPOLoop).Item("POStatus")) = 70, "Approved", IIf(Val(dtQRItemHdr.Rows(intPOLoop).Item("POStatus")) = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending to Approve", "")))))
                    If Trim(strValue) <> "" Then
                        Response.Write("&nbsp;<sup>" & strValue & "</sup>&nbsp;")
                    End If
                    Response.Write("</td>")
                End If

                ' Retail Price
                If blnShowRetailPrice Then
                    Response.Write("<td width='1%' nowrap valign='middle' align='right' class='BorderBottom BorderRightSilver'>&nbsp;")
                    Response.Write("" & Format(Val(dtQRItemHdr.Rows(intPOLoop).Item("RetailPrice")), "##0.##") & "&nbsp;")
                    Response.Write("</td>")
                End If

                strFilter = " POID = '" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "'"

                For intShpLoop = 0 To intShpVal
                    strShip = "" : intSzVal = 0
                    If Not IsNothing(dtShip) AndAlso dtShip.Rows.Count > 0 AndAlso intShpLoop < dtShip.Rows.Count Then strShip = Trim(dtShip.Rows(intShpLoop).Item("ShipToID"))
                    If Not IsNothing(dtSize) AndAlso dtSize.Rows.Count > 0 Then intSzVal = dtSize.Rows.Count - 1
                    For intSzLoop = 0 To intSzVal
                        strSize = ""
                        If Not IsNothing(dtSize) AndAlso dtSize.Rows.Count > 0 AndAlso intSzLoop < dtSize.Rows.Count Then strSize = Trim(dtSize.Rows(intShpLoop).Item("SizeID"))

                        dblOrderQty = 0 : dblInspectedQty = 0 : dblAvailQty = 0 : dblAcceptQty = 0
                        strValue1 = strFilter
                        strValue1 &= IIf(Trim(strShip) <> "", " AND ShipToID = '" & strShip & "'", "")
                        strValue1 &= IIf(Trim(strSize) <> "", " AND SizeID = '" & strSize & "'", "")

                        dblOrderQty = FrontObject.ComputeDataTable(IIf(intTable < 1, dtQRItemHdr, IIf(intTable > 1, dtShip, dtSize)), "Sum(OrderQty)", strValue1)
                        dblInspectedQty = FrontObject.ComputeDataTable(IIf(intTable < 1, dtQRItemHdr, IIf(intTable > 1, dtShip, dtSize)), "Sum(EarlierInspected)", strValue1)
                        dblAvailQty = FrontObject.ComputeDataTable(IIf(intTable < 1, dtQRItemHdr, IIf(intTable > 1, dtShip, dtSize)), "Sum(AvailableQty)", strValue1)
                        dblAcceptQty = FrontObject.ComputeDataTable(IIf(intTable < 1, dtQRItemHdr, IIf(intTable > 1, dtShip, dtSize)), "Sum(AcceptedQty)", strValue1)
                        dblTOrderQty += dblOrderQty : dblTInspectedQty += dblInspectedQty : dblTAvailQty += dblAvailQty : dblTAcceptQty += dblAcceptQty

                        If intTable > 0 Then
                            ' Order Qty
                            Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2'>")
                            Response.Write("<input type='text' id='txtOrderQty_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' name='txtOrderQty_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' " _
                                & " value='" & Format(dblOrderQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right;' />")
                            Response.Write("<input type='hidden' id='hdShipSizeID_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' name='hdShipSizeID_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' " _
                                & " value='" & strShip & "|" & strSize & "' />")
                            Response.Write("</td>")

                            ' Inspected Earlier
                            Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2'>")
                            Response.Write("<input type='text' id='txtInspEarlier_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' name='txtInspEarlier__" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' " _
                                & " value='" & Format(dblInspectedQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right;' />")
                            Response.Write("</td>")

                            ' Available Qty
                            Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2'>")
                            Response.Write("<input type='text' id='txtAvailableQty_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' name='txtAvailableQty_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' " _
                                & " value='" & Format(dblAvailQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right; " _
                                & " " & IIf(dblAvailQty > dblOrderQty - dblInspectedQty, "color:Red;", "") & "' />")
                            Response.Write("</td>")

                            ' Accepted Qty
                            Response.Write("<td align='right' valign='top' nowrap class='BorderRightSilver BorderBottom questext2'>")
                            Response.Write("<input type='text' id='txtAcceptedQty_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' name='txtAcceptedQty_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' " _
                                & " value='" & Format(dblAcceptQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right; " _
                                & " " & IIf(dblAvailQty > dblAvailQty, "color:Red;", "") & "'/>")
                            Response.Write("</td>")
                        End If
                    Next
                Next

                ' Total Order Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2'>")
                Response.Write("<input type='text' id='txtOrderQtyTotal_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' name='txtOrderQtyTotal_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' " _
                    & " value='" & Format(dblTOrderQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right;' />")
                Response.Write("</td>")

                ' Total Inspected Earlier
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2'>")
                Response.Write("<input type='text' id='txtInspEarlierTotal_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' name='txtInspEarlierTotal_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' " _
                    & " value='" & Format(dblTInspectedQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right;' />")
                Response.Write("</td>")

                ' Total Available Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2'>")
                Response.Write("<input type='text' id='txtAvailableQtyTotal_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' name='txtAvailableQtyTotal_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' " _
                    & " value='" & Format(dblTAvailQty, "##0") & "'  " & IIf(intMode > 0, "", "readonly") & "  class='InputNoBorder XXSmall' style='width:99%; text-align:Right; " _
                    & " " & IIf(dblTAvailQty > dblTOrderQty - dblTInspectedQty, "color:Red;", "") & "' onchange = 'GetFieldQtyTotal(" & Chr(34) & "AvailableQty" & Chr(34) & ")' />")
                Response.Write("</td>")

                ' Total Accepted Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderBottom questext2'>")
                Response.Write("<input type='text' id='txtAcceptedQtyTotal_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' name='txtAcceptedQtyTotal_" & Trim(dtQRItemHdr.Rows(intPOLoop).Item("POID")) & "' " _
                    & " value='" & Format(dblTAcceptQty, "##0") & "'  " & IIf(intMode > 0, "", "readonly") & "  class='InputNoBorder XXSmall' style='width:99%; text-align:Right; " _
                    & " " & IIf(dblTAvailQty > dblTAvailQty, "color:Red;", "") & "' onchange = 'GetFieldQtyTotal(" & Chr(34) & "AcceptedQty" & Chr(34) & ")' />")
                Response.Write("</td>")
                Response.Write("</tr>")

                dblGTOrderQty += dblTOrderQty : dblGTInspectedQty += dblTInspectedQty : dblGTAvailQty += dblTAvailQty : dblGTAcceptQty += dblTAcceptQty
                intPOLoop += 1
            End While

            Response.Write("<tr style='" & IIf(intPOLoop > 1, "", "visibility:hidden; ") & "'>")
            Response.Write("<td align='left' colspan = '" & (intTotalColumn - 4) & "' valign='top' nowrap class='BorderRightSilver BorderBottom questext2 Bold yellow'>&nbsp;Grand Total&nbsp;</td>")

            ' Grand Total Order Qty
            Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 yellow'>")
            Response.Write("<input type='text' id='txtOrderQtyGTotal' name='txtOrderQtyGTotal' " _
                & " value='" & Format(dblGTOrderQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right; background-color: transparent;' />")
            Response.Write("</td>")

            ' Grand Total Inspected Earlier
            Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 yellow'>")
            Response.Write("<input type='text' id='txtInspEarlierGTotal' name='txtInspEarlierGTotal' " _
                & " value='" & Format(dblGTInspectedQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right; background-color: transparent;' />")
            Response.Write("</td>")

            ' Grand Total Available Qty
            Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 yellow'>")

            Response.Write("<input type='text' id='txtAvailableQtyGTotal' name='txtAvailableQtyGTotal' " _
                & " value='" & Format(dblGTAvailQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right; " _
                & " " & IIf(dblGTAvailQty > dblGTOrderQty - dblGTInspectedQty, "color:Red;", "") & " background-color: transparent;' />")
            Response.Write("</td>")

            ' Grand Total Accepted Qty
            Response.Write("<td align='right' valign='top' nowrap class='BorderBottom questext2 yellow'>")
            Response.Write("<input type='text' id='txtAcceptedQtyGTotal' name='txtAcceptedQtyGTotal' " _
                & " value='" & Format(dblGTAcceptQty, "##0") & "' readonly class='InputNoBorder XXSmall' style='width:99%; text-align:Right; " _
                & " " & IIf(dblGTAvailQty > dblGTAvailQty, "color:Red;", "") & " background-color: transparent; '/>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------
            Response.Write("</table>")
        End Sub

        Private Sub DisplayQRItemDetails_QuantityDetailsRow(ByVal sRow As String, ByVal sCaption As String, ByVal blnDetail As Boolean, Optional ByVal IsUnitReadOnly As Boolean = False, Optional ByVal IsUnitPage As Boolean = True)
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap " & IIf(blnDetail, "width='40%'", "width='80%' colspan='5'") & " align='left' valign='middle' class='BorderTop questext2'>&nbsp;" & sCaption & "&nbsp;</td>")

            If blnDetail Then
                ' ---- Pallet -------------------------------------------------------
                Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>")
                DisplayHTMLText("Qty_Pallet_" & sRow & "_Qty", 14, "120px", 0)
                Response.Write("</td>")
                ' ----=--------------------------------------------------------

                ' ---- Master -------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>")
                DisplayHTMLText("Qty_Master_" & sRow & "_Qty", 14, "120px", 0)
                Response.Write("</td>")

                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>")
                DisplayHTMLText("Qty_Master_" & sRow & "_Page", 8, "120px", 2)
                Response.Write("</td>")
                ' ----=--------------------------------------------------------

                ' ---- Inner --------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>")
                DisplayHTMLText("Qty_Inner_" & sRow & "_Qty", 14, "120px", 0)
                Response.Write("</td>")
                ' -------------------------------------------------------------
            End If

            ' ---- Units --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLText("Qty_Unit_" & sRow & "_Qty", 14, "120px", 0, IsUnitReadOnly)
            Response.Write("</td>")

            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            If IsUnitPage Then DisplayHTMLText("Qty_Unit_" & sRow & "_Page", 8, "120px", 2)
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

        End Sub

        Private Function BuildJScript_QRItemDetails_QuantityDetails() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append(" FillCombo(GetValueObj('cboOverall_InspectionResultID'), InspectionResultArray, GetValueObj('hdOverall_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Prompt if PO has balance --------------------------------
            scScript.Append("function jsOnSave_QuantityDetails_ValidateIfPOHasBalance() { " & vbNewLine)
            'scScript.Append("   var sBalQ, sMsg, oTxtQ;" & vbNewLine)
            'scScript.Append("   sBalQ = getNumeric(GetValue('txtQty_Unit_Order_Qty')); " & vbNewLine)
            'scScript.Append("   sBalQ -= getNumeric(GetValue('txtQty_Unit_Inspected_Qty')); " & vbNewLine)
            'scScript.Append("   sBalQ -= getNumeric(GetValue('txtQty_Unit_Offered_Qty')); " & vbNewLine)
            'scScript.Append("   sBalQ -= getNumeric(GetValue('txtQty_Unit_POShort_Qty')); " & vbNewLine)

            'scScript.Append("   if(sBalQ > 0) { " & vbNewLine)
            'scScript.Append("       sMsg = sBalQ + ' unit(s) still has balance to inspect!\n\nClick OK to mark the balance unit to be inspected later during next visit.\n\nClick CANCEL to go back and fix the Quantities.';" & vbNewLine)
            'scScript.Append("       if(!confirm(sMsg)) {" & vbNewLine)
            'scScript.Append("           oTxtQ = GetValueObj('txtQty_Unit_POShort_Qty'); " & vbNewLine)
            'scScript.Append("           if(oTxtQ != null) oTxtQ.focus();" & vbNewLine)
            'scScript.Append("           return false;" & vbNewLine)
            'scScript.Append("       } " & vbNewLine)
            'scScript.Append("   } " & vbNewLine)

            'scScript.Append("   SetValue('hdQuantityDetails_FurtherInspectionReqd',((sBalQ > 0) ? 1 : 0) ); " & vbNewLine)
            scScript.Append("   return true;" & vbNewLine)
            scScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            ' ------- Prompt if PO has balance --------------------------------
            scScript.Append("function OnChange_OfferedQty() { " & vbNewLine)
            scScript.Append("   var objOfferedQty, sBalQ;" & vbNewLine)
            scScript.Append("   // ------------ Validate Numeric & Calc Page ------------------- " & vbNewLine)
            scScript.Append("   // Packed Quantity" & vbNewLine)
            scScript.Append("   SetValue('txtQty_Unit_Packed_Qty',getInteger(GetValue('txtQty_Unit_Packed_Qty'))); " & vbNewLine)
            scScript.Append("   computePage('txtQty_Unit_Order_Qty','txtQty_Unit_Packed_Qty','txtQty_Unit_Packed_Page'); " & vbNewLine)

            scScript.Append("   // Unpacked Quantity" & vbNewLine)
            scScript.Append("   SetValue('txtQty_Unit_Unpacked_Qty',getInteger(GetValue('txtQty_Unit_Unpacked_Qty'))); " & vbNewLine)
            scScript.Append("   computePage('txtQty_Unit_Order_Qty','txtQty_Unit_Unpacked_Qty','txtQty_Unit_Unpacked_Page'); " & vbNewLine)

            scScript.Append("   // Unfinished Quantity" & vbNewLine)
            scScript.Append("   SetValue('txtQty_Unit_Unfinished_Qty',getInteger(GetValue('txtQty_Unit_Unfinished_Qty'))); " & vbNewLine)
            scScript.Append("   computePage('txtQty_Unit_Order_Qty','txtQty_Unit_Unfinished_Qty','txtQty_Unit_Unfinished_Page'); " & vbNewLine)

            scScript.Append("   // Offered Quantity" & vbNewLine)
            scScript.Append("   SetValue('txtQty_Unit_Offered_Qty',getInteger(GetValue('txtQty_Unit_Offered_Qty'))); " & vbNewLine)
            scScript.Append("   computePage('txtQty_Unit_Order_Qty','txtQty_Unit_Offered_Qty','txtQty_Unit_Offered_Page'); " & vbNewLine)
            scScript.Append("   // ------------------------------------------------------------- " & vbNewLine)

            scScript.Append("   sBalQ = getNumeric(GetValue('txtQty_Unit_Offered_Qty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValue('txtQty_Unit_Packed_Qty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValue('txtQty_Unit_Unpacked_Qty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValue('txtQty_Unit_Unfinished_Qty')); " & vbNewLine)

            scScript.Append("   objOfferedQty = GetValueObj('txtQty_Unit_Offered_Qty');" & vbNewLine)
            scScript.Append("   if(objOfferedQty == null) return;" & vbNewLine)

            If (blnShipToBreakUP Or blnSizeBreakUP) Then
                scScript.Append("   if(sBalQ != 0) { " & vbNewLine)
                scScript.Append("       objOfferedQty.className = objOfferedQty.className.replace('InputNoBorder', 'InputBorder'); " & vbNewLine)
                scScript.Append("   } " & vbNewLine)
                scScript.Append("   else { " & vbNewLine)
                scScript.Append("       objOfferedQty.className = objOfferedQty.className.replace('InputBorder', 'InputNoBorder'); " & vbNewLine)
                scScript.Append("   } " & vbNewLine)
            End If
            scScript.Append("   objOfferedQty.style.borderColor = (sBalQ != 0) ? 'red' : 'silver';" & vbNewLine)

            scScript.Append("   sBalQ = getNumeric(GetValue('txtQty_Unit_Order_Qty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValue('txtQty_Unit_Inspected_Qty'));" & vbNewLine)

            scScript.Append("   if(getInteger(objOfferedQty.value) < sBalQ) " & vbNewLine)
            scScript.Append("       sBalQ = getInteger(objOfferedQty.value);" & vbNewLine)

            scScript.Append("   SetValue('txtQty_Unit_Accepted_Qty',sBalQ); " & vbNewLine)
            If (Not blnShipToBreakUP AndAlso Not blnSizeBreakUP) Then
                scScript.Append("   OnChange_AcceptedQty();" & vbNewLine)
            End If
            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------

            ' ------- Prompt if PO has balance --------------------------------
            scScript.Append("function OnChange_AcceptedQty() { " & vbNewLine)
            scScript.Append("   var objAcceptedQty, objTrPOShortQty, sBalQ, oTxtQ;" & vbNewLine)
            scScript.Append("   objAcceptedQty = GetValueObj('txtQty_Unit_Accepted_Qty');" & vbNewLine)
            scScript.Append("   objTrPOShortQty = GetValueObj('trQtyDetail_POShort_Qty');" & vbNewLine)

            scScript.Append("   if(objAcceptedQty == null)  return;" & vbNewLine)
            scScript.Append("   computePage('txtQty_Unit_Order_Qty','txtQty_Unit_Accepted_Qty','txtQty_Unit_Accepted_Page'); " & vbNewLine)

            scScript.Append("   sBalQ = getNumeric(GetValue('txtQty_Unit_Order_Qty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValue('txtQty_Unit_Inspected_Qty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(objAcceptedQty.value); " & vbNewLine)

            scScript.Append("   objAcceptedQty.style.borderColor = ((sBalQ >= 0) ? 'silver' : 'red');" & vbNewLine)
            scScript.Append("   GetValueObj('chkFurtherInspection').checked = (sBalQ > 0); " & vbNewLine)
            scScript.Append("   SetValue('txtQty_Unit_POShort_Qty', ((sBalQ > 0) ? sBalQ : 0)); " & vbNewLine)
            scScript.Append("   computePage('txtQty_Unit_Order_Qty','txtQty_Unit_POShort_Qty','txtQty_Unit_POShort_Page'); " & vbNewLine)

            scScript.Append("   objTrPOShortQty.style.display = ( (sBalQ > 0) ? '' : 'none'); " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------

            ' ------- Calculate Total ----------------------------------------
            scScript.Append("function GetFieldQtyTotal(jFieldName) { " & vbNewLine)
            scScript.Append(" var iTotQty =0, obj; " & vbNewLine)
            For intLoop = 0 To dtQRItemHdr.Rows.Count - 1
                scScript.Append(" obj = GetValueObj('txt'+jFieldName+'Total_" & Trim(dtQRItemHdr.Rows(intLoop).Item("POID")) & "'); " & vbNewLine)
                scScript.Append(" if(obj !=null) { " & vbNewLine)
                scScript.Append("       checkNumeric(obj, 0); " & vbNewLine)
                scScript.Append("       iTotQty += getNumeric(obj.value); " & vbNewLine)
                scScript.Append("   } " & vbNewLine)
            Next
            scScript.Append(" SetValue('txt'+jFieldName+'GTotal', ((iTotQty > 0) ? iTotQty : 0)); " & vbNewLine)

            If blnCartonPackDetails Then
                scScript.Append(" OnChange_PKG_ME_QtyValue(jFieldName,'Pallet'); " & vbNewLine)
                scScript.Append(" OnChange_PKG_ME_QtyValue(jFieldName,'Master'); " & vbNewLine)
                scScript.Append(" OnChange_PKG_ME_QtyValue(jFieldName,'Inner'); " & vbNewLine)
            End If

            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------
            Return scScript
        End Function

        Private Sub GetQRItemDetails_QuantityDetails()
            If intInspectionMode < 2 AndAlso Not blnShipToBreakUP AndAlso Not blnSizeBreakUP Then
                GetQRItemDetails_QuantityDetailsWithOutSizeShipWise()
            Else
                GetQRItemDetails_QuantityDetailsWithSizeShipWise()
            End If
        End Sub

        Private Sub GetQRItemDetails_QuantityDetailsWithOutSizeShipWise()
            Dim blnDirty As Boolean

            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Overall_InspectionResultID", Trim(Request("hdOverall_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Remark", Trim(Request("txtQty_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save Packed Quantity ---------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Pallet_Packed_Qty", Val(Request("txtQty_Pallet_Packed_Qty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Pallet_Packed_Page", Val(Request("txtQty_Pallet_Packed_Page")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Master_Packed_Qty", Val(Request("txtQty_Master_Packed_Qty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Master_Packed_Page", Val(Request("txtQty_Master_Packed_Page")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Inner_Packed_Qty", Val(Request("txtQty_Inner_Packed_Qty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Inner_Packed_Page", Val(Request("txtQty_Inner_Packed_Page")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_Packed_Qty", Val(Request("txtQty_Unit_Packed_Qty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_Packed_Page", Val(Request("txtQty_Unit_Packed_Page")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unpacked Quantity -------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_Unpacked_Qty", Val(Request("txtQty_Unit_Unpacked_Qty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_Unpacked_Page", Val(Request("txtQty_Unit_Unpacked_Page")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unfinished Quantity -----------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_Unfinished_Qty", Val(Request("txtQty_Unit_Unfinished_Qty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_Unfinished_Page", Val(Request("txtQty_Unit_Unfinished_Page")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save Offered Quantity --------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_Offered_Page", Val(Request("txtQty_Unit_Offered_Page")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save Accepted Quantity -------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_Accepted_Page", Val(Request("txtQty_Unit_Accepted_Page")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save PO Short Quantity -------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_POShort_Qty", Val(Request("txtQty_Unit_POShort_Qty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Qty_Unit_POShort_Page", Val(Request("txtQty_Unit_POShort_Page")), False)
            ' -----------------------------------------------------------------

            ' ------- GET QR Item Header Values -------------------------------
            blnDirty = False
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "FurtherInspectionReqd", Val(Request("chkFurtherInspection")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "AvailableQty", Val(Request("txtQty_Unit_Offered_Qty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "AcceptedQty", Val(Request("txtQty_Unit_Accepted_Qty")), blnDirty)
            If blnDirty Then dtQRItemHdr.Rows(0).Item("recDirty") = 1
            ' -----------------------------------------------------------------
        End Sub

        Private Sub GetQRItemDetails_QuantityDetailsWithSizeShipWise()
            Dim blnDirty As Boolean
            Dim arr(), strVal As String
            Dim dr() As DataRow
            ' ------- GET QR Item Header Values -------------------------------
            For intLoop = 0 To dtQRItemHdr.Rows.Count - 1
                blnDirty = False
                blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(intLoop), "AvailableQty", Val(Request("txtAvailableQtyTotal_" & Trim(dtQRItemHdr.Rows(intLoop).Item("POID")))), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(intLoop), "AcceptedQty", Val(Request("txtAcceptedQtyTotal_" & Trim(dtQRItemHdr.Rows(intLoop).Item("POID")))), blnDirty)
                If blnDirty Then dtQRItemHdr.Rows(intLoop).Item("recDirty") = 1

                ' ------- Get Port & Size Wise Values -----------------------------
                If ((dtShip Is Nothing OrElse dtShip.Rows.Count < 1) AndAlso (dtSize Is Nothing OrElse dtSize.Rows.Count < 1)) Then Continue For
                strVal = Trim(Request("hdShipSizeID_" & Trim(dtQRItemHdr.Rows(intLoop).Item("POID"))))
                If Not String.IsNullOrEmpty(strVal) Then
                    arr = strVal.Split("|")
                    If arr.Length < 2 Then ReDim Preserve arr(1)
                    If (Not String.IsNullOrEmpty(arr(0)) AndAlso dtShip IsNot Nothing AndAlso dtShip.Rows.Count > 1) Then
                        dr = dtShip.Select("ShipToID = '" & arr(0) & "' ")
                    End If

                    If (Not String.IsNullOrEmpty(arr(1)) AndAlso dtSize IsNot Nothing AndAlso dtSize.Rows.Count > 1) Then
                        dr = dtSize.Select("SizeID = '" & arr(1) & "' ")
                    End If
                End If
                ' -----------------------------------------------------------------
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_QuantityDetails(ByRef strQryUpdate As String) As Boolean
            If intInspectionMode < 2 AndAlso Not blnShipToBreakUP AndAlso Not blnSizeBreakUP Then
                Return SaveQRItemDetails_QuantityDetailsWithOutSizeShipWise(strQryUpdate)
            Else
                Return SaveQRItemDetails_QuantityDetailsWithSizeShipWise(strQryUpdate)
            End If
        End Function

        Private Function SaveQRItemDetails_QuantityDetailsWithOutSizeShipWise(ByRef strQryUpdate As String) As Boolean
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " Overall_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Overall_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Overall_InspectionResultID")) & "'") & ", " & _
                " Qty_Remark = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Qty_Remark")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Qty_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Packed Quantity ---------------------------
            strQryUpdate &= " Qty_Pallet_Packed_Qty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Pallet_Packed_Qty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Pallet_Packed_Qty"))) & ", " & _
                " Qty_Pallet_Packed_Page = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Pallet_Packed_Page")) = 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Pallet_Packed_Page"))) & ", " & _
                " Qty_Master_Packed_Qty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Master_Packed_Qty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Master_Packed_Qty"))) & ", " & _
                " Qty_Master_Packed_Page = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Master_Packed_Page")) = 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Master_Packed_Page"))) & ", " & _
                " Qty_Inner_Packed_Qty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Inner_Packed_Qty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Inner_Packed_Qty"))) & ", " & _
                " Qty_Inner_Packed_Page = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Inner_Packed_Page")) = 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Inner_Packed_Page"))) & ", " & _
                " Qty_Unit_Packed_Qty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Packed_Qty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Packed_Qty"))) & ", " & _
                " Qty_Unit_Packed_Page = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Packed_Page")) = 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Packed_Page"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unpacked Quantity -------------------------
            strQryUpdate &= " Qty_Unit_Unpacked_Qty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unpacked_Qty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unpacked_Qty"))) & ", " & _
                " Qty_Unit_Unpacked_Page = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unpacked_Page")) = 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unpacked_Page"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unfinished Quantity -----------------------
            strQryUpdate &= " Qty_Unit_Unfinished_Qty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unfinished_Qty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unfinished_Qty"))) & ", " & _
                " Qty_Unit_Unfinished_Page = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unfinished_Page")) = 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Unfinished_Page"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Offered Quantity --------------------------
            strQryUpdate &= " Qty_Unit_Offered_Page = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Offered_Page")) = 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Offered_Page"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Accepted Quantity --------------------------
            strQryUpdate &= " Qty_Unit_Accepted_Page = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Accepted_Page")) = 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_Accepted_Page"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save PO Short Quantity -------------------------
            strQryUpdate &= " Qty_Unit_POShort_Qty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_POShort_Qty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_POShort_Qty"))) & ", " & _
                " Qty_Unit_POShort_Page = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_POShort_Page")) = 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Qty_Unit_POShort_Page"))) & ", "
            ' -----------------------------------------------------------------

            Return True
        End Function

        Private Function SaveQRItemDetails_QuantityDetailsWithSizeShipWise(ByRef strQryUpdate As String) As Boolean
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " Overall_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Overall_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Overall_InspectionResultID")) & "'") & ", " & _
                " Qty_Remark = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Qty_Remark")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Qty_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Update into QR PO Item Details --------------------------
            For intLoop = 0 To dtQRItemHdr.Rows.Count - 1
                If Val(dtQRItemHdr.Rows(intLoop).Item("recDirty")) > 0 AndAlso (Trim(strQRPOItemDtlID) <> "" OrElse Trim(dtQRItemHdr.Rows(intLoop).Item("QRPOItemID")) <> "") Then
                    strQry = " UPDATE QRPOItemDtl SET " & _
                        " AcceptedQty = " & Val(dtQRItemHdr.Rows(intLoop).Item("AcceptedQty")) & ", " & _
                        " AvailableQty = " & Val(dtQRItemHdr.Rows(intLoop).Item("AvailableQty")) & "  " & _
                       "  WHERE pRowID = '" & Trim(dtQRItemHdr.Rows(intLoop).Item("QRPOItemID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Packaging - Appearance And Labeling "
        Public Sub DisplayQRItemDetails_PackagingAppearance()
            If Not blnPackagingAppearance Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_PackagingAppearanceAndLabeling")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_PackagingAppearanceAndLabeling' id='exHdrQRItemDetails_PackagingAppearanceAndLabeling' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Collapse Icon -----------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_PackagingAppearanceAndLabeling" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_PackagingAppearanceAndLabeling' id='exImgQRItemDetails_PackagingAppearanceAndLabeling' />")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Caption -----------------------------------------------
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_PackagingAppearanceAndLabeling' name='anctblQRItemDetails_PackagingAppearanceAndLabeling' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_PackagingAppearanceAndLabeling" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Packaging - Appearance And Labeling")
            Response.Write("</a></td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Level --------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("LEVEL</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("PKG_App_InspectionLevelID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("RESULT</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("PKG_App_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top & Close -------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_PackagingAppearanceAndLabeling" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Packaging - Appearance And Labeling Details =========================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_PackagingAppearanceAndLabeling' id='exQRItemDetails_PackagingAppearanceAndLabeling' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            ' ================= Packaging - Appearance ==============================================
            Response.Write("<td colspan='4' valign='top' class='silver BorderTopWhite BorderLeftSilver BorderRightSilver'>")

            Response.Write("<table width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRightWhite questext2 Bold'>&nbsp;Description&nbsp;</td>")
            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderRightWhite questext2 Bold'>")
            Response.Write("&nbsp;<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")>")
            Response.Write("Sample<br />Size</a>&nbsp;</td>")

            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='questext2 Bold'>")
            Response.Write("&nbsp;<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>")
            Response.Write("Result</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            DisplayQRItemDetails_PackagingAppearanceRow("Pallet", "Pallet Packing")
            DisplayQRItemDetails_PackagingAppearanceRow("Master", "Master Packing")
            DisplayQRItemDetails_PackagingAppearanceRow("Inner", "Inner Packing")
            DisplayQRItemDetails_PackagingAppearanceRow("Unit", "Unit Packing")
            DisplayQRItemDetails_PackagingAppearanceRow("ShippingMark", "Shipping Mark")
            ' -----------------------------------------------------------------
            Response.Write("</table></td>")
            ' =======================================================================================

            ' ================= Packaging - Labeling Details ========================================
            Response.Write("<td colspan='6' valign='top' class='silver BorderTopWhite BorderRightSilver'>")
            Response.Write("<table width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")
            Response.Write("<td width='1%' nowrap align='right' class='silver BorderRightWhite questext2 Bold' valign='middle'>&nbsp;</td>")
            Response.Write("<td width='39%' nowrap align='center' class='silver BorderRightWhite questext2 Bold' valign='middle'>")
            Response.Write("<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "550" & Chr(34) & ")>")
            Response.Write("Description</a>&nbsp;</td>")

            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRightWhite questext2 Bold'>")
            Response.Write("&nbsp;<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")>")
            Response.Write("Sample<br />Size</a>&nbsp;</td>")

            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='questext2 Bold'>")
            Response.Write("&nbsp;<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>")
            Response.Write("Result</a>&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            Dim strOnChange As String
            If dtPkgApperance IsNot Nothing AndAlso dtPkgApperance.Rows.Count > 0 Then
                For intLoop = 0 To dtPkgApperance.Rows.Count - 1
                    strOnChange = ""
                    Response.Write("<tr height='24' class='white'>")
                    Response.Write("<td width='1%' nowrap align='right' class='BorderRight BorderTop questext2' valign='middle'>&nbsp;" & (intLoop + 1) & "</td>")
                    Response.Write("<td width = '39%' nowrap align='left' class='BorderRight BorderTop questext2' valign='middle'>")
                    Response.Write("" & Trim(dtPkgApperance.Rows(intLoop).Item("DescrIDDs")) & "")
                    Response.Write("<input type='hidden' name='hdPkgApperance_pRowID' id='hdPkgApperance_pRowID' value='" & Trim(dtPkgApperance.Rows(intLoop).Item("pRowID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPkgApperance_DescrID' id='hdPkgApperance_PkgApperanceID' value='" & Trim(dtPkgApperance.Rows(intLoop).Item("DescrID")) & "' />")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td width = '30%' nowrap align='center' valign='middle' class='BorderTop questext2'>")

                    If blnSampleSizeCode Then
                        strOnChange = "jsChangeSampleSize(" & Chr(34) & "PkgApperance_SampleSizeID" & Chr(34) & "," & Chr(34) & "PkgApperance_SampleSizeValue" & Chr(34) & "," & intLoop & ")"
                    Else : strOnChange = "SetComboValueByStr(" & Chr(34) & "cboPkgApperance_SampleSizeID" & Chr(34) & "," & Chr(34) & "hdPkgApperance_SampleSizeID" & Chr(34) & "," & intLoop & ")"
                    End If

                    Response.Write("<input type='hidden' name='hdPkgApperance_SampleSizeID' id='hdPkgApperance_SampleSizeID' value='" & Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) & "' />")
                    Response.Write("&nbsp;<select id='cboPkgApperance_SampleSizeID' name='cboPkgApperance_SampleSizeID' " _
                        & " " & IIf(intMode > 0, " onchange='" & strOnChange & "'  ", " disabled ") & " " _
                        & " class='InputBorder questext2' style='width:120px;'></select>&nbsp;")

                    Response.Write("<input type='text' id='txtPkgApperance_SampleSizeValue' name='txtPkgApperance_SampleSizeValue' maxlength='10' " _
                        & " value='" & Format(Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeValue")), 0) & "' " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", "readOnly") & " " _
                        & " class='" & IIf(intMode > 0, " InputBorder ", " InputNoBorder ") & " questext2' " _
                        & " style='width:40px;Text-Align:right;" _
                        & " " & IIf(blnSampleSizeCode AndAlso Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) = "" AndAlso Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeValue")) > 0, "", "display:none;") & "' />")
                    Response.Write("</td>")

                    Response.Write("<td width = '30%' nowrap align='center' valign='middle' class='BorderTop questext2'>")
                    Response.Write("<input type='hidden' name='hdPkgApperance_InspectionResultID' id='hdPkgApperance_InspectionResultID' value='" & dtPkgApperance.Rows(intLoop).Item("InspectionResultID") & "' />")
                    Response.Write("<select id='cboPkgApperance_InspectionResultID' name='cboPkgApperance_InspectionResultID' ")
                    Response.Write("    onchange='SetComboValue(this.value, GetValueIndexObj(" & Chr(34) & "hdPkgApperance_InspectionResultID" & Chr(34) & ", " & Chr(34) & intLoop & Chr(34) & "))' ")
                    Response.Write("    " & IIf(intMode > 0, "", " disabled ") & " class='InputBorder questext2' style='width:120px;'></select>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                Next
            End If
            ' -----------------------------------------------------------------            
            Response.Write("</table></td>")

            ' =======================================================================================
            Response.Write("</tr>")
            ' =======================================================================================================================

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_PackagingAppearanceAndLabeling' name = 'exQRItemDetails_PackagingAppearanceAndLabeling' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;Remarks&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_PackagingAppearanceAndLabeling' name = 'exQRItemDetails_PackagingAppearanceAndLabeling' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtPKG_App_Remark' name='txtPKG_App_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Sub DisplayQRItemDetails_PackagingAppearanceRow(ByVal sField As String, ByVal sCaption As String)
            Dim strStyle, strOnChange As String
            strStyle = "" : strOnChange = ""
            If Not sField.ToLower().StartsWith("unit") AndAlso Not sField.ToLower().StartsWith("ship") Then
                If IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sField & "_SpecificationQty")) OrElse Val(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sField & "_SpecificationQty")) <= 0 Then strStyle = "style='display:none'"
            End If

            Response.Write("<tr height='24' class='white' " & strStyle & ">")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & sCaption & "&nbsp;</td>")

            If blnSampleSizeCode Then strOnChange = "jsChangeSampleSize(" & Chr(34) & "PKG_App_" & sField & "_SampleSizeID" & Chr(34) & "," & Chr(34) & "PKG_App_" & sField & "_SampleSizeValue" & Chr(34) & ")"
            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLCombo("PKG_App_" & sField & "_SampleSizeID", "100px", strOnChange, "PKG_App_" & sField & "_SampleSizeValue")
            Response.Write("</td>")

            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderTop questext2'>")
            DisplayHTMLCombo("PKG_App_" & sField & "_InspectionResultID", "100px")
            Response.Write("</td>")
            Response.Write("</tr>")

        End Sub

        Private Function BuildJScript_QRItemDetails_PackagingAppearance() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_InspectionLevelID'), InspectionLevelArray, GetValueObj('hdPKG_App_InspectionLevelID')); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_App_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Pallet Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_Pallet_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPKG_App_Pallet_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtPKG_App_Pallet_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_Pallet_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_App_Pallet_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Master Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_Master_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPKG_App_Master_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtPKG_App_Master_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_Master_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_App_Master_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Inner Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_Inner_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPKG_App_Inner_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtPKG_App_Inner_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_Inner_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_App_Inner_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Unit Combo -----------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_Unit_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPKG_App_Unit_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtPKG_App_Unit_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_Unit_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_App_Unit_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Shipping Mark Combo --------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_ShippingMark_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPKG_App_ShippingMark_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtPKG_App_ShippingMark_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboPKG_App_ShippingMark_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_App_ShippingMark_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            '-----------Load Combo for Label Description ----------------------
            scScript.Append("   jsFillPackagingApperanceLabelDescriptionCombo(); " & vbNewLine)
            scScript.Append("function jsFillPackagingApperanceLabelDescriptionCombo() { " & vbNewLine)
            scScript.Append("   var i, objID; " & vbNewLine)
            scScript.Append("   objID = GetValueObj('hdPkgApperance_pRowID'); " & vbNewLine)
            scScript.Append("   if(objID == null) return; " & vbNewLine)

            scScript.Append("   if(objID.length == null) {      " & vbNewLine)
            scScript.Append("               FillCombo(GetValueObj('cboPkgApperance_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPkgApperance_SampleSizeID')," & IIf(blnSampleSizeCode, "GetValueObj('txtPkgApperance_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("               FillCombo(GetValueObj('cboPkgApperance_InspectionResultID'), InspectionResultArray, GetValueObj('hdPkgApperance_InspectionResultID')); " & vbNewLine)
            scScript.Append("           } " & vbNewLine)
            scScript.Append("       else { " & vbNewLine)
            scScript.Append("           for(i=0; i < objID.length; i++) { " & vbNewLine)
            scScript.Append("              FillCombo(GetValueIndexObj('cboPkgApperance_SampleSizeID',i), SampleSizeIDArray, GetValueIndexObj('hdPkgApperance_SampleSizeID',i)," & IIf(blnSampleSizeCode, "GetValueIndexObj('txtPkgApperance_SampleSizeValue',i)", "null") & "); " & vbNewLine)
            scScript.Append("              FillCombo(GetValueIndexObj('cboPkgApperance_InspectionResultID',i), InspectionResultArray, GetValueIndexObj('hdPkgApperance_InspectionResultID',i)); " & vbNewLine)
            scScript.Append("           } // for" & vbNewLine)
            scScript.Append("       } " & vbNewLine)
            scScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            ' ------- Get Object Values to Save -------------------------------
            scScript.Append("function jsOnSave_PackagingAppearance_LabelDetails() { " & vbNewLine)
            scScript.Append("   var i, sSaveStr='', oHdRowID, oHdSampleSizeID, otxtSampleSizeVal, oHdInspResult; " & vbNewLine)
            scScript.Append("   oHdRowID = GetValueObj('hdPkgApperance_DescrID'); " & vbNewLine)
            scScript.Append("   oHdSampleSizeID = GetValueObj('hdPkgApperance_SampleSizeID'); " & vbNewLine)
            scScript.Append("   otxtSampleSizeVal = GetValueObj('txtPkgApperance_SampleSizeValue'); " & vbNewLine)
            scScript.Append("   oHdInspResult = GetValueObj('hdPkgApperance_InspectionResultID'); " & vbNewLine)

            scScript.Append("   SetValue('hdSavePackagingApperanceLabelDescription',''); " & vbNewLine)
            scScript.Append("   if(oHdRowID == null) return true;" & vbNewLine)

            scScript.Append("   if(oHdRowID.length == null) {" & vbNewLine)
            scScript.Append("               sSaveStr = oHdRowID.value +'|'+ oHdSampleSizeID.value" & vbNewLine)
            scScript.Append("                   +'|'+ otxtSampleSizeVal.value +'|'+ oHdInspResult.value;" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("       else {" & vbNewLine)
            scScript.Append("           for(i=0; i < oHdRowID.length; i++) {" & vbNewLine)
            scScript.Append("               sSaveStr += ((sSaveStr=='') ? '' : '~') " & vbNewLine)
            scScript.Append("                   + oHdRowID[i].value +'|'+ oHdSampleSizeID[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ otxtSampleSizeVal[i].value +'|'+ oHdInspResult[i].value;" & vbNewLine)
            scScript.Append("               } // for " & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("   SetValue('hdSavePackagingApperanceLabelDescription',sSaveStr); " & vbNewLine)
            scScript.Append("   return true; " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------

            Return scScript
        End Function

        Private Sub GetQRItemDetails_PackagingAppearance()
            If Not blnPackagingAppearance Then Return
            ' ================= Packaging - Apperance Details =======================================
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_InspectionLevelID", Trim(Request("hdPKG_App_InspectionLevelID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_InspectionResultID", Trim(Request("hdPKG_App_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Remark", Trim(Request("txtPKG_App_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Pallet Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Pallet_SampleSizeID", Trim(Request("hdPKG_App_Pallet_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Pallet_SampleSizeValue", Val(Request("txtPKG_App_Pallet_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Pallet_InspectionResultID", Trim(Request("hdPKG_App_Pallet_InspectionResultID")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Master Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Master_SampleSizeID", Trim(Request("hdPKG_App_Master_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Master_SampleSizeValue", Val(Request("txtPKG_App_Master_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Master_InspectionResultID", Trim(Request("hdPKG_App_Master_InspectionResultID")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Inner Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Inner_SampleSizeID", Trim(Request("hdPKG_App_Inner_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Inner_SampleSizeValue", Val(Request("txtPKG_App_Inner_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Inner_InspectionResultID", Trim(Request("hdPKG_App_Inner_InspectionResultID")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Unit Details ----------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Unit_SampleSizeID", Trim(Request("hdPKG_App_Unit_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Unit_SampleSizeValue", Val(Request("txtPKG_App_Unit_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_Unit_InspectionResultID", Trim(Request("hdPKG_App_Unit_InspectionResultID")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Shipping Mark Details -------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_ShippingMark_SampleSizeID", Trim(Request("hdPKG_App_ShippingMark_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_ShippingMark_SampleSizeValue", Val(Request("txtPKG_App_ShippingMark_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_App_ShippingMark_InspectionResultID", Trim(Request("hdPKG_App_ShippingMark_InspectionResultID")), False)
            ' -----------------------------------------------------------------
            ' =======================================================================================

            ' ================= Packaging - Labeling Details ========================================
            Dim drDetails() As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            arrRowDetail = Split(Request("hdSavePackagingApperanceLabelDescription"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 4 Then ReDim Preserve arrDetails(3)
                drDetails = dtPkgApperance.Select("DescrID = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length > 0 Then
                    If Trim(drDetails(0).Item("SampleSizeID")) <> Trim(arrDetails(1)) _
                            Or Val(drDetails(0).Item("SampleSizeValue")) <> Val(arrDetails(2)) _
                            Or Trim(drDetails(0).Item("InspectionResultID")) <> Trim(arrDetails(3)) Then
                        drDetails(0).Item("SampleSizeID") = Trim(arrDetails(1))
                        drDetails(0).Item("SampleSizeValue") = Val(arrDetails(2))
                        drDetails(0).Item("InspectionResultID") = Trim(arrDetails(3))
                        drDetails(0).Item("recDirty") = 1
                    End If
                End If
            Next
            ' =======================================================================================
        End Sub

        Private Function SaveQRItemDetails_PackagingAppearance(ByRef strQryUpdate As String) As Boolean
            If Not blnPackagingAppearance Then Return True
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " PKG_App_InspectionLevelID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_InspectionLevelID")) = "" Or Trim(dtQRItemDtl.Rows(0).Item("PKG_App_InspectionLevelID")) = Trim(dtHdr.Rows(0).Item("InspectionLevelID")), "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_InspectionLevelID")) & "'") & ", " & _
                " PKG_App_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_InspectionResultID")) & "'") & ", " & _
                " PKG_App_Remark = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Remark")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Pallet Details ----------------------------
            strQryUpdate &= " PKG_App_Pallet_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Pallet_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Pallet_SampleSizeID")) & "'") & ", " & _
                " PKG_App_Pallet_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_App_Pallet_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_App_Pallet_SampleSizeValue"))) & ", " & _
                " PKG_App_Pallet_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Pallet_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Pallet_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Master Details ----------------------------
            strQryUpdate &= " PKG_App_Master_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Master_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Master_SampleSizeID")) & "'") & ", " & _
                " PKG_App_Master_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_App_Master_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_App_Master_SampleSizeValue"))) & ", " & _
                " PKG_App_Master_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Master_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Master_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Inner Details ----------------------------
            strQryUpdate &= " PKG_App_Inner_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Inner_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Inner_SampleSizeID")) & "'") & ", " & _
                " PKG_App_Inner_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_App_Inner_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_App_Inner_SampleSizeValue"))) & ", " & _
                " PKG_App_Inner_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Inner_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Inner_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unit Details ------------------------------
            strQryUpdate &= " PKG_App_Unit_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Unit_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Unit_SampleSizeID")) & "'") & ", " & _
                " PKG_App_Unit_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_App_Unit_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_App_Unit_SampleSizeValue"))) & ", " & _
                " PKG_App_Unit_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Unit_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_Unit_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Shipping Mark Details ---------------------
            strQryUpdate &= " PKG_App_ShippingMark_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_ShippingMark_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_ShippingMark_SampleSizeID")) & "'") & ", " & _
                " PKG_App_ShippingMark_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_App_ShippingMark_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_App_ShippingMark_SampleSizeValue"))) & ", " & _
                " PKG_App_ShippingMark_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_App_ShippingMark_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_App_ShippingMark_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            Dim strNewID As String
            Dim blnSaveRecord As Boolean
            ' ------- Save Labelling Details ----------------------------------
            For intLoop = 0 To dtPkgApperance.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtPkgApperance.Rows(intLoop).Item("recDirty")) < 1 Then Continue For
                blnSaveRecord = Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) <> "" Or Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) <> ""
                If Not blnSaveRecord AndAlso blnSampleSizeCode Then
                    blnSaveRecord = Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeValue")) > 0
                End If

                If Trim(dtPkgApperance.Rows(intLoop).Item("pRowID")) = "" Then
                    If blnSaveRecord Then
                        strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_PKG_App_Details")
                        strQry = " INSERT INTO QRPOItemDtl_PKG_App_Details (pRowID, LocID, QRHdrID, QRPOItemDtlID, ItemID, ColorID, " & _
                            "       DescrID, SampleSizeID, SampleSizeValue, InspectionResultID, recEnable, recAddDt, recDt, recUser)  " & _
                            " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRID & "', " & _
                            " " & IIf(Trim(strQRPOItemDtlID) = "", "NULL", "'" & strQRPOItemDtlID & "'") & ",  " & _
                            " " & IIf(Trim(strItemID) = "", "NULL", "'" & strItemID & "'") & ",  " & _
                            " " & IIf(Trim(strColorID) = "", "NULL", "'" & strColorID & "'") & ",  " & _
                            " " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("DescrID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("DescrID")) & "'") & ",  " & _
                            " " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                            " " & IIf(Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeValue")) <= 0, "NULL", Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeValue"))) & ",  " & _
                            " " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                            " 1, getDate(), getdate(),'" & CommonFxn.User.ID & "')"
                    End If
                Else
                    strNewID = Trim(dtPkgApperance.Rows(intLoop).Item("pRowID"))
                    If blnSaveRecord Then
                        strQry = " UPDATE QRPOItemDtl_PKG_App_Details SET " & _
                            "   SampleSizeID = " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                            "   SampleSizeValue = " & IIf(Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeValue")) <= 0, "NULL", Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeValue"))) & ",  " & _
                            "   InspectionResultID = " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                            "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                            " WHERE pRowID = '" & strNewID & "' "
                    Else
                        strQry = " DELETE QRPOItemDtl_PKG_App_Details WHERE pRowID = '" & strNewID & "' "
                    End If
                End If
                If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            Next
            ' -----------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Packaging Measurement, Weight and Quantity "
        Public Sub DisplayQRItemDetails_PackagingMeasurement()
            If Not blnPackagingMeasurement Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_PackagingMeasurementWeightQuantity")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_PackagingMeasurementWeightQuantity' id='exHdrQRItemDetails_PackagingMeasurementWeightQuantity' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Collapse Icon -----------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_PackagingMeasurementWeightQuantity" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_PackagingMeasurementWeightQuantity' id='exImgQRItemDetails_PackagingMeasurementWeightQuantity' />")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Caption -----------------------------------------------
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_PackagingMeasurementWeightQuantity' name='anctblQRItemDetails_PackagingMeasurementWeightQuantity' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_PackagingMeasurementWeightQuantity" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Packaging Measurement, Weight and Quantity")
            Response.Write("</a></td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Level --------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("LEVEL</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("PKG_Me_InspectionLevelID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("RESULT</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("PKG_Me_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top & Close -------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_PackagingMeasurementWeightQuantity" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Barcode Details =====================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_PackagingMeasurementWeightQuantity' id='exQRItemDetails_PackagingMeasurementWeightQuantity' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' class='silver'>")

            Response.Write("<table width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")
            Response.Write("<td nowrap width='6%' rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;Package&nbsp;</td>")
            Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            Response.Write("&nbsp;<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")>")
            Response.Write("Sample<br />Size</a>&nbsp;</td>")

            Response.Write("<td nowrap width='45%' colspan='5' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;Specification&nbsp;</td>")
            Response.Write("<td nowrap width='45%' colspan='5' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;Findings&nbsp;</td>")

            Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            Response.Write("&nbsp;<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>")
            Response.Write("Result</a>&nbsp;</td>")

            If blnCartonPackDetails Then
                Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("&nbsp;Available<br/>Quantity&nbsp;</td>")
                Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("&nbsp;Inspected<br/>Quantity&nbsp;</td>")
                Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("&nbsp;Accepted<br/>Quantity&nbsp;</td>")
            End If
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;L&nbsp;</td>")
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;B&nbsp;</td>")
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;H&nbsp;</td>")
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;Wt.&nbsp;</td>")
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightSilver BorderTopWhite questext2 Bold'>&nbsp;Qnty.&nbsp;</td>")

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;L&nbsp;</td>")
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;B&nbsp;</td>")
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;H&nbsp;</td>")
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;Wt.&nbsp;</td>")
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='silver BorderRightSilver BorderTopWhite questext2 Bold'>&nbsp;Qnty.&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            DisplayQRItemDetails_PackagingMeasurementRow("Pallet")
            DisplayQRItemDetails_PackagingMeasurementRow("Master")
            DisplayQRItemDetails_PackagingMeasurementRow("Inner")
            DisplayQRItemDetails_PackagingMeasurementRow("Unit")
            ' -----------------------------------------------------------------
            Response.Write("</table></td></tr>")
            ' =======================================================================================

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_PackagingMeasurementWeightQuantity' name = 'exQRItemDetails_PackagingMeasurementWeightQuantity' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;Remarks&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_PackagingMeasurementWeightQuantity' name = 'exQRItemDetails_PackagingMeasurementWeightQuantity' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtPKG_Me_Remark' name='txtPKG_Me_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Sub DisplayQRItemDetails_PackagingMeasurementRow(ByVal sRow As String)
            Dim dVal1, dVal2 As Double
            Dim strStyle, strOnChange As String

            strStyle = "" : strOnChange = ""
            If Not sRow.ToLower().StartsWith("unit") Then
                If IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) OrElse Val(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) <= 0 Then strStyle = "style='display:none'"
            End If

            Response.Write("<tr height='24' class='white' " & strStyle & ">")
            Response.Write("<td nowrap width='6%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & sRow & "&nbsp;</td>")

            If blnSampleSizeCode Then strOnChange = "jsChangeSampleSize(" & Chr(34) & "PKG_Me_" & sRow & "_SampleSizeID" & Chr(34) & "," & Chr(34) & "PKG_Me_" & sRow & "_SampleSizeValue" & Chr(34) & ")"
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            DisplayHTMLCombo("PKG_Me_" & sRow & "_SampleSizeID", "100px", strOnChange, "PKG_Me_" & sRow & "_SampleSizeValue")
            Response.Write("</td>")

            ' ==== Specifications ========================================================================================
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationL", 8, "100%", 2, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationB", 8, "100%", 2, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationH", 8, "100%", 2, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationWt", 12, "100%", 3, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            If sRow.ToLower().StartsWith("unit") Then
                Response.Write("&nbsp;")
            Else
                DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationQty", 8, "100%", 0, True, "", "")
            End If
            Response.Write("</td>")
            ' ----=--------------------------------------------------------
            ' ============================================================================================================

            ' ==== Findings ==============================================================================================
            ' ---- Dimension Length ---------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL")) Then dVal1 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL"), "0.##"))
            dVal2 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_FindingL"), "0.##"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL")) Then strStyle = "border-color:red;"

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_FindingL", 8, "100%", 2, False, _
                "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationL" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingL" & Chr(34) & ")'", strStyle)
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Dimension Breadth --------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB")) Then dVal1 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB"), "0.##"))
            dVal2 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_FindingB"), "0.##"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB")) Then strStyle = "border-color:red;"

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_FindingB", 8, "100%", 2, False, _
                "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationB" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingB" & Chr(34) & ")'", strStyle)
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Dimension Height ---------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH")) Then dVal1 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH"), "0.##"))
            dVal2 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_FindingH"), "0.##"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH")) Then strStyle = "border-color:red;"

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_FindingH", 8, "100%", 2, False, _
                "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationH" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingH" & Chr(34) & ")'", strStyle)
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Weight -------------------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt")) Then dVal1 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt"), "0.###"))
            dVal2 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_FindingWt"), "0.###"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt")) Then strStyle = "border-color:red;"

            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_FindingWt", 12, "100%", 3, False, _
                "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationWt" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingWt" & Chr(34) & ")'", strStyle)
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Quantity -----------------------------------------------
            Response.Write("<td nowrap width='9%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            If sRow.ToLower().StartsWith("unit") Then
                Response.Write("&nbsp;")
            Else
                dVal1 = dVal2 = 0 : strStyle = "" : strOnChange = ""
                If Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) Then dVal1 = dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")
                dVal2 = dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_FindingQty")
                If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) Then strStyle = "border-color:red;"
                strOnChange = "onchange='OnChange_PKG_ME_FindingQty(" & Chr(34) & sRow & Chr(34) & ")' "

                DisplayHTMLText("PKG_Me_" & sRow & "_FindingQty", 8, "99%", 0, False, strOnChange, strStyle)
            End If
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ============================================================================================================

            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            DisplayHTMLCombo("PKG_Me_" & sRow & "_InspectionResultID", "100px")
            Response.Write("</td>")

            If blnCartonPackDetails Then
                ' ---- Inspected Quantity -------------------------------------
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
                If sRow.ToLower().StartsWith("unit") Then
                    Response.Write("&nbsp;")
                Else
                    dVal1 = dVal2 = 0 : strStyle = "" : strOnChange = ""
                    dVal1 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_InspectedQty"), "0"))
                    dVal2 = Val(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_FindingQty"))
                    dVal2 = Convert.ToDouble(Format(IIf(dVal2 > 0, (dblGTInspectedQty / dVal2), dblGTInspectedQty), "0"))
                    If (dVal2 <> dVal1) Then strStyle = "border-color:red;"
                    If dVal1 < 1 Then dVal1 = dVal2
                    strOnChange = "onchange=javascript:OnChange_PKG_ME_QtyValue('InspectedQty','" & sRow & "');"

                    Response.Write("<input type='text' id='txtPKG_Me_" & sRow & "_InspectedQty' name='txtPKG_Me_" & sRow & "_InspectedQty' maxlength='8' " _
                       & " value='" & Format(dVal1, "0") & "' " & IIf(intMode > 0, strOnChange, " readOnly ") & " " _
                       & " class='" & IIf(intMode > 0, " InputBorder ", " InputNoBorder ") & " questext2' style='width:99%;Text-Align:right;" & strStyle & "' />")
                End If
                Response.Write("</td>")
                ' -------------------------------------------------------------

                ' ---- Available Quantity--------------------------------------
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
                If sRow.ToLower().StartsWith("unit") Then
                    Response.Write("&nbsp;")
                Else
                    dVal1 = dVal2 = 0 : strStyle = "" : strOnChange = ""
                    dVal1 = Convert.ToDouble(Format(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_AvailableQty"), "0"))
                    dVal2 = Val(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_FindingQty"))
                    dVal2 = Convert.ToDouble(Format(IIf(dVal2 > 0, (dblGTAvailQty / dVal2), dblGTAvailQty), "0"))
                    If (dVal2 <> dVal1) Then strStyle = "border-color:red;"
                    If dVal1 < 1 Then dVal1 = dVal2
                    strOnChange = "onchange=javascript:OnChange_PKG_ME_QtyValue('AvailableQty','" & sRow & "');"

                    Response.Write("<input type='text' id='txtPKG_Me_" & sRow & "_AvailableQty' name='txtPKG_Me_" & sRow & "_AvailableQty' maxlength='8' " _
                       & " value='" & Format(dVal1, "0") & "' " & IIf(intMode > 0, strOnChange, " readOnly ") & " " _
                       & " class='" & IIf(intMode > 0, " InputBorder ", " InputNoBorder ") & " questext2' style='width:99%;Text-Align:right;" & strStyle & "' />")
                End If
                Response.Write("</td>")
                ' -------------------------------------------------------------

                ' ---- Accepted Quantity --------------------------------------
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
                If sRow.ToLower().StartsWith("unit") Then
                    Response.Write("&nbsp;")
                Else
                    dVal1 = dVal2 = 0 : strStyle = "" : strOnChange = ""
                    dVal1 = Convert.ToDouble(Format(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_AcceptedQty")), "0"))
                    dVal2 = Val(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_FindingQty"))
                    dVal2 = Convert.ToDouble(Format(IIf(dVal2 > 0, (dblGTAcceptQty / dVal2), dblGTAcceptQty), "0"))
                    If (dVal2 <> dVal1) Then strStyle = "border-color:red;"
                    If dVal1 < 1 Then dVal1 = dVal2

                    strOnChange = "onchange=javascript:OnChange_PKG_ME_QtyValue('AcceptedQty','" & sRow & "');"

                    Response.Write("<input type='text' id='txtPKG_Me_" & sRow & "_AcceptedQty' name='txtPKG_Me_" & sRow & "_AcceptedQty' maxlength='8' " _
                       & " value='" & Format(dVal1, "0") & "' " & IIf(intMode > 0, strOnChange, " readOnly ") & " " _
                       & " class='" & IIf(intMode > 0, " InputBorder ", " InputNoBorder ") & " questext2' style='width:99%;Text-Align:right;" & strStyle & "' />")

                End If
                Response.Write("</td>")
                ' -------------------------------------------------------------
            End If
            Response.Write("</tr>")
        End Sub

        Private Function BuildJScript_QRItemDetails_PackagingMeasurement() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_InspectionLevelID'), InspectionLevelArray, GetValueObj('hdPKG_Me_InspectionLevelID')); " & vbNewLine)
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_Me_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Pallet Combo ---------------------------------------
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_Pallet_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPKG_Me_Pallet_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtPKG_Me_Pallet_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_Pallet_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_Me_Pallet_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Master Combo ---------------------------------------
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_Master_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPKG_Me_Master_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtPKG_Me_Master_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_Master_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_Me_Master_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Inner Combo ---------------------------------------
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_Inner_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPKG_Me_Inner_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtPKG_Me_Inner_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_Inner_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_Me_Inner_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Unit Combo -----------------------------------------
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_Unit_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdPKG_Me_Unit_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtPKG_Me_Unit_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append(" FillCombo(GetValueObj('cboPKG_Me_Unit_InspectionResultID'), InspectionResultArray, GetValueObj('hdPKG_Me_Unit_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Change Of Quantity --------------------------------------
            scScript.Append("function OnChange_PKG_ME_FindingQty(jParentFieldName) { " & vbNewLine)
            scScript.Append(" OnChange_PKG_ME_QtyValue('AvailableQty',jParentFieldName); " & vbNewLine)
            scScript.Append(" OnChange_PKG_ME_QtyValue('InspectedQty',jParentFieldName); " & vbNewLine)
            scScript.Append(" OnChange_PKG_ME_QtyValue('AcceptedQty',jParentFieldName); " & vbNewLine)
            scScript.Append(" compareNumValues('txtPKG_Me_'+jParentFieldName+'_SpecificationQty','txtPKG_Me_'+jParentFieldName+'_FindingQty'); " & vbNewLine)
            scScript.Append(" } " & vbNewLine)

            scScript.Append("function OnChange_PKG_ME_QtyValue(jFieldName,jParentFieldName) { " & vbNewLine)
            scScript.Append("   var iTotQty = 0, iFindingQty, iFieldQty, objField; " & vbNewLine)
            scScript.Append("   objField = GetValueObj('txtPKG_Me_'+jParentFieldName+'_'+jFieldName); " & vbNewLine)
            scScript.Append("   if(objField == null) return; " & vbNewLine)
            scScript.Append("   checkNumeric(objField, 0); " & vbNewLine)

            scScript.Append("   iFieldQty = getNumeric(objField.value); " & vbNewLine)
            scScript.Append("   iFindingQty = getNumeric(GetValue('txtPKG_Me_'+jParentFieldName+'_FindingQty')); " & vbNewLine)
            scScript.Append("   iTotQty = getNumeric(GetValue('txt'+jFieldName+'GTotal')); " & vbNewLine)
            scScript.Append("   iFindingQty = ((iFindingQty > 0) ? (iTotQty/iFindingQty) : iTotQty); " & vbNewLine)

            scScript.Append("   objField.style.borderColor = ((iFindingQty != iFieldQty) ? 'red' : 'silver');" & vbNewLine)
            scScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------

            Return scScript
        End Function

        Private Sub GetQRItemDetails_PackagingMeasurement()
            If Not blnPackagingMeasurement Then Return
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_InspectionLevelID", Trim(Request("hdPKG_Me_InspectionLevelID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_InspectionResultID", Trim(Request("hdPKG_Me_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Remark", Trim(Request("txtPKG_Me_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Pallet Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_SampleSizeID", Trim(Request("hdPKG_Me_Pallet_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_SampleSizeValue", Val(Request("txtPKG_Me_Pallet_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_InspectionResultID", Trim(Request("hdPKG_Me_Pallet_InspectionResultID")), False)

            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_FindingL", Val(Request("txtPKG_Me_Pallet_FindingL")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_FindingB", Val(Request("txtPKG_Me_Pallet_FindingB")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_FindingH", Val(Request("txtPKG_Me_Pallet_FindingH")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_FindingWt", Val(Request("txtPKG_Me_Pallet_FindingWt")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_FindingQty", Val(Request("txtPKG_Me_Pallet_FindingQty")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Master Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_SampleSizeID", Trim(Request("hdPKG_Me_Master_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_SampleSizeValue", Val(Request("txtPKG_Me_Master_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_InspectionResultID", Trim(Request("hdPKG_Me_Master_InspectionResultID")), False)

            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_FindingL", Val(Request("txtPKG_Me_Master_FindingL")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_FindingB", Val(Request("txtPKG_Me_Master_FindingB")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_FindingH", Val(Request("txtPKG_Me_Master_FindingH")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_FindingWt", Val(Request("txtPKG_Me_Master_FindingWt")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_FindingQty", Val(Request("txtPKG_Me_Master_FindingQty")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Inner Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_SampleSizeID", Trim(Request("hdPKG_Me_Inner_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_SampleSizeValue", Val(Request("txtPKG_Me_Inner_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_InspectionResultID", Trim(Request("hdPKG_Me_Inner_InspectionResultID")), False)

            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_FindingL", Val(Request("txtPKG_Me_Inner_FindingL")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_FindingB", Val(Request("txtPKG_Me_Inner_FindingB")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_FindingH", Val(Request("txtPKG_Me_Inner_FindingH")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_FindingWt", Val(Request("txtPKG_Me_Inner_FindingWt")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_FindingQty", Val(Request("txtPKG_Me_Inner_FindingQty")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Unit Details ----------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Unit_SampleSizeID", Trim(Request("hdPKG_Me_Unit_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Unit_SampleSizeValue", Val(Request("txtPKG_Me_Unit_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Unit_InspectionResultID", Trim(Request("hdPKG_Me_Unit_InspectionResultID")), False)

            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Unit_FindingL", Val(Request("txtPKG_Me_Unit_FindingL")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Unit_FindingB", Val(Request("txtPKG_Me_Unit_FindingB")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Unit_FindingH", Val(Request("txtPKG_Me_Unit_FindingH")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Unit_FindingWt", Val(Request("txtPKG_Me_Unit_FindingWt")), False)
            ' -----------------------------------------------------------------

            If blnCartonPackDetails Then
                ' Pallet
                FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_AvailableQty", Val(Request("txtPKG_Me_Pallet_AvailableQty")), False)
                FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_InspectedQty", Val(Request("txtPKG_Me_Pallet_InspectedQty")), False)
                FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Pallet_AcceptedQty", Val(Request("txtPKG_Me_Pallet_AcceptedQty")), False)

                ' Master
                FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_AvailableQty", Val(Request("txtPKG_Me_Master_AvailableQty")), False)
                FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_InspectedQty", Val(Request("txtPKG_Me_Master_InspectedQty")), False)
                FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Master_AcceptedQty", Val(Request("txtPKG_Me_Master_AcceptedQty")), False)

                ' Inner
                FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_AvailableQty", Val(Request("txtPKG_Me_Inner_AvailableQty")), False)
                FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_InspectedQty", Val(Request("txtPKG_Me_Inner_InspectedQty")), False)
                FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PKG_Me_Inner_AcceptedQty", Val(Request("txtPKG_Me_Inner_AcceptedQty")), False)
            End If

        End Sub

        Private Function SaveQRItemDetails_PackagingMeasurement(ByRef strQryUpdate As String) As Boolean
            If Not blnPackagingMeasurement Then Return True
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " PKG_Me_InspectionLevelID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_InspectionLevelID")) = "" Or Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_InspectionLevelID")) = Trim(dtHdr.Rows(0).Item("InspectionLevelID")), "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_InspectionLevelID")) & "'") & ", " & _
                " PKG_Me_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Remark = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Remark")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Pallet Details ----------------------------
            strQryUpdate &= " PKG_Me_Pallet_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_SampleSizeID")) & "'") & ", " & _
                " PKG_Me_Pallet_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_SampleSizeValue"))) & ", " & _
                " PKG_Me_Pallet_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Pallet_FindingL = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingL")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingL"))) & ", " & _
                " PKG_Me_Pallet_FindingB = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingB")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingB"))) & ", " & _
                " PKG_Me_Pallet_FindingH = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingH")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingH"))) & ", " & _
                " PKG_Me_Pallet_FindingWt = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingWt")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingWt"))) & ", " & _
                " PKG_Me_Pallet_FindingQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_FindingQty"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Master Details ----------------------------
            strQryUpdate &= " PKG_Me_Master_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_SampleSizeID")) & "'") & ", " & _
                " PKG_Me_Master_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_SampleSizeValue"))) & ", " & _
                " PKG_Me_Master_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Master_FindingL = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingL")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingL"))) & ", " & _
                " PKG_Me_Master_FindingB = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingB")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingB"))) & ", " & _
                " PKG_Me_Master_FindingH = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingH")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingH"))) & ", " & _
                " PKG_Me_Master_FindingWt = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingWt")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingWt"))) & ", " & _
                " PKG_Me_Master_FindingQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_FindingQty"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Inner Details ----------------------------
            strQryUpdate &= " PKG_Me_Inner_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_SampleSizeID")) & "'") & ", " & _
                " PKG_Me_Inner_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_SampleSizeValue"))) & ", " & _
                " PKG_Me_Inner_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Inner_FindingL = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingL")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingL"))) & ", " & _
                " PKG_Me_Inner_FindingB = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingB")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingB"))) & ", " & _
                " PKG_Me_Inner_FindingH = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingH")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingH"))) & ", " & _
                " PKG_Me_Inner_FindingWt = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingWt")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingWt"))) & ", " & _
                " PKG_Me_Inner_FindingQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_FindingQty"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unit Details ------------------------------
            strQryUpdate &= " PKG_Me_Unit_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_SampleSizeID")) & "'") & ", " & _
                " PKG_Me_Unit_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_SampleSizeValue"))) & ", " & _
                " PKG_Me_Unit_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Unit_FindingL = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_FindingL")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_FindingL"))) & ", " & _
                " PKG_Me_Unit_FindingB = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_FindingB")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_FindingB"))) & ", " & _
                " PKG_Me_Unit_FindingH = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_FindingH")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_FindingH"))) & ", " & _
                " PKG_Me_Unit_FindingWt = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_FindingWt")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Unit_FindingWt"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save NO Of Packs -------------------------------
            If blnCartonPackDetails Then

                ' Pallet
                strQryUpdate &= " PKG_Me_Pallet_AvailableQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_AvailableQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_AvailableQty"))) & ", " & _
                   " PKG_Me_Pallet_InspectedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_InspectedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_InspectedQty"))) & ", " & _
                   " PKG_Me_Pallet_AcceptedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_AcceptedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Pallet_AcceptedQty"))) & ", "

                ' Master
                strQryUpdate &= " PKG_Me_Master_AvailableQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_AvailableQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_AvailableQty"))) & ", " & _
                 " PKG_Me_Master_InspectedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_InspectedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_InspectedQty"))) & ", " & _
                 " PKG_Me_Master_AcceptedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_AcceptedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Master_AcceptedQty"))) & ", "

                ' Inner
                strQryUpdate &= " PKG_Me_Inner_AvailableQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_AvailableQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_AvailableQty"))) & ", " & _
                 " PKG_Me_Inner_InspectedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_InspectedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_InspectedQty"))) & ", " & _
                 " PKG_Me_Inner_AcceptedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_AcceptedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PKG_Me_Inner_AcceptedQty"))) & ", "
            End If
            Return True
            ' -----------------------------------------------------------------

        End Function
#End Region

#Region " Barcodes "
        Public Sub DisplayQRItemDetails_Barcodes()
            If Not blnBarcodes Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Barcodes")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_Barcodes' id='exHdrQRItemDetails_Barcodes' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Collapse Icon -----------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_Barcodes" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_Barcodes' id='exImgQRItemDetails_Barcodes' />")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Caption -----------------------------------------------
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_Barcodes' name='anctblQRItemDetails_Barcodes' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_Barcodes" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Barcodes")
            Response.Write("</a></td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Level --------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("LEVEL</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("Barcode_InspectionLevelID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("RESULT</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("Barcode_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top & Close -------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_Barcodes" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Barcode Details =====================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_Barcodes' id='exQRItemDetails_Barcodes' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' class='silver'>")

            Response.Write("<table width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;Package&nbsp;</td>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write("&nbsp;<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")>")
            Response.Write("Sample<br />Size</a>&nbsp;</td>")

            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;Specification&nbsp;</td>")
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;Visual&nbsp;</td>")
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;Scan&nbsp;</td>")

            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            Response.Write("&nbsp;<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>")
            Response.Write("Result</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            DisplayQRItemDetails_BarcodesRow("Pallet")
            DisplayQRItemDetails_BarcodesRow("Master")
            DisplayQRItemDetails_BarcodesRow("Inner")
            DisplayQRItemDetails_BarcodesRow("Unit")
            ' -----------------------------------------------------------------
            Response.Write("</table></td></tr>")
            ' =======================================================================================

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_Barcodes' name = 'exQRItemDetails_Barcodes' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;Remarks&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_Barcodes' name = 'exQRItemDetails_Barcodes' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtBarcode_Remark' name='txtBarcode_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Sub DisplayQRItemDetails_BarcodesRow(ByVal sRow As String)
            Dim strValue1, strValue2, strStyle As String

            strStyle = "" : strValue1 = ""
            If Not sRow.ToLower().StartsWith("unit") Then
                If IsDBNull(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) OrElse Val(dtQRItemDtl.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) <= 0 Then strStyle = "style='display:none'"
            End If

            ' ---- Barcode Of --------------------------------------------
            Response.Write("<tr height='24' class='white' " & strStyle & ">")
            Response.Write("<td nowrap width='6%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & sRow & "&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Sample Size Code --------------------------------------
            If blnSampleSizeCode Then strValue1 = "jsChangeSampleSize(" & Chr(34) & "Barcode_" & sRow & "_SampleSizeID" & Chr(34) & "," & Chr(34) & "Barcode_" & sRow & "_SampleSizeValue" & Chr(34) & ")"
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLCombo("Barcode_" & sRow & "_SampleSizeID", "100px", strValue1, "Barcode_" & sRow & "_SampleSizeValue")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Specificstion as per PO -------------------------------
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("Barcode_" & sRow & "_Specification", 50, , , True, "", "text-align:center")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Visual Barcode ----------------------------------------
            strValue1 = "" : strValue2 = "" : strStyle = ""
            strValue1 = dtQRItemDtl.Rows(0).Item("Barcode_" & sRow & "_Specification")
            strValue2 = dtQRItemDtl.Rows(0).Item("Barcode_" & sRow & "_Visual")
            If Trim(strValue1) <> "" And (Trim(strValue2) = "" Or Trim(strValue2) <> Trim(strValue1)) Then strStyle = "border-color:red;"
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("Barcode_" & sRow & "_Visual", 50, , , , _
                "onblur='compareValues(" & Chr(34) & "txtBarcode_" & sRow & "_Specification" & Chr(34) & "," & Chr(34) & "txtBarcode_" & sRow & "_Visual" & Chr(34) & ")'", _
                strStyle & "text-align:center")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Scanned Barcode ---------------------------------------
            strValue1 = "" : strValue2 = "" : strStyle = ""
            strValue1 = dtQRItemDtl.Rows(0).Item("Barcode_" & sRow & "_Specification")
            strValue2 = dtQRItemDtl.Rows(0).Item("Barcode_" & sRow & "_Scan")
            If Trim(strValue1) <> "" And (Trim(strValue2) = "" Or Trim(strValue2) <> Trim(strValue1)) Then strStyle = "border-color:red;"
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("Barcode_" & sRow & "_Scan", 50, , , , _
                "onblur='compareValues(" & Chr(34) & "txtBarcode_" & sRow & "_Specification" & Chr(34) & "," & Chr(34) & "txtBarcode_" & sRow & "_Scan" & Chr(34) & ")'", _
                strStyle & "text-align:center")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Result -------------------------------------
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            DisplayHTMLCombo("Barcode_" & sRow & "_InspectionResultID", "100px")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

        End Sub

        Private Function BuildJScript_QRItemDetails_Barcodes() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_InspectionLevelID'), InspectionLevelArray, GetValueObj('hdBarcode_InspectionLevelID')); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_InspectionResultID'), InspectionResultArray, GetValueObj('hdBarcode_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Pallet Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_Pallet_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdBarcode_Pallet_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtBarcode_Pallet_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_Pallet_InspectionResultID'), InspectionResultArray, GetValueObj('hdBarcode_Pallet_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Master Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_Master_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdBarcode_Master_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtBarcode_Master_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_Master_InspectionResultID'), InspectionResultArray, GetValueObj('hdBarcode_Master_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Inner Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_Inner_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdBarcode_Inner_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtBarcode_Inner_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_Inner_InspectionResultID'), InspectionResultArray, GetValueObj('hdBarcode_Inner_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Unit Combo -----------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_Unit_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdBarcode_Unit_SampleSizeID')," & IIf(blnSampleSizeCode, " GetValueObj('txtBarcode_Unit_SampleSizeValue')", "null") & "); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboBarcode_Unit_InspectionResultID'), InspectionResultArray, GetValueObj('hdBarcode_Unit_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            Return scScript
        End Function

        Private Sub GetQRItemDetails_Barcodes()
            If Not blnBarcodes Then Return
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_InspectionLevelID", Trim(Request("hdBarcode_InspectionLevelID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_InspectionResultID", Trim(Request("hdBarcode_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Remark", Trim(Request("txtBarcode_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Pallet Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Pallet_SampleSizeID", Trim(Request("hdBarcode_Pallet_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Pallet_SampleSizeValue", Val(Request("txtBarcode_Pallet_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Pallet_InspectionResultID", Trim(Request("hdBarcode_Pallet_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Pallet_Visual", Trim(Request("txtBarcode_Pallet_Visual")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Pallet_Scan", Trim(Request("txtBarcode_Pallet_Scan")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Master Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Master_SampleSizeID", Trim(Request("hdBarcode_Master_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Master_SampleSizeValue", Val(Request("txtBarcode_Master_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Master_InspectionResultID", Trim(Request("hdBarcode_Master_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Master_Visual", Trim(Request("txtBarcode_Master_Visual")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Master_Scan", Trim(Request("txtBarcode_Master_Scan")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Inner Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Inner_SampleSizeID", Trim(Request("hdBarcode_Inner_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Inner_SampleSizeValue", Val(Request("txtBarcode_Inner_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Inner_InspectionResultID", Trim(Request("hdBarcode_Inner_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Inner_Visual", Trim(Request("txtBarcode_Inner_Visual")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Inner_Scan", Trim(Request("txtBarcode_Inner_Scan")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Unit Details ----------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Unit_SampleSizeID", Trim(Request("hdBarcode_Unit_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Unit_SampleSizeValue", Val(Request("txtBarcode_Unit_SampleSizeValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Unit_InspectionResultID", Trim(Request("hdBarcode_Unit_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Unit_Visual", Trim(Request("txtBarcode_Unit_Visual")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "Barcode_Unit_Scan", Trim(Request("txtBarcode_Unit_Scan")), False)
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_Barcodes(ByRef strQryUpdate As String) As Boolean
            If Not blnBarcodes Then Return True
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " Barcode_InspectionLevelID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_InspectionLevelID")) = "" Or Trim(dtQRItemDtl.Rows(0).Item("Barcode_InspectionLevelID")) = Trim(dtHdr.Rows(0).Item("InspectionLevelID")), "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_InspectionLevelID")) & "'") & ", " & _
                " Barcode_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_InspectionResultID")) & "'") & ", " & _
                " Barcode_Remark = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Remark")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Pallet Details ----------------------------
            strQryUpdate &= " Barcode_Pallet_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_SampleSizeID")) & "'") & ", " & _
                " Barcode_Pallet_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_SampleSizeValue"))) & ", " & _
                " Barcode_Pallet_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_InspectionResultID")) & "'") & ", " & _
                " Barcode_Pallet_Visual = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_Visual")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_Visual")), "'", "''") & "'") & ", " & _
                " Barcode_Pallet_Scan = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_Scan")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Pallet_Scan")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Master Details ----------------------------
            strQryUpdate &= " Barcode_Master_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Master_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_Master_SampleSizeID")) & "'") & ", " & _
                " Barcode_Master_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Barcode_Master_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Barcode_Master_SampleSizeValue"))) & ", " & _
                " Barcode_Master_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Master_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_Master_InspectionResultID")) & "'") & ", " & _
                " Barcode_Master_Visual = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Master_Visual")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Master_Visual")), "'", "''") & "'") & ", " & _
                " Barcode_Master_Scan = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Master_Scan")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Master_Scan")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Inner Details -----------------------------
            strQryUpdate &= " Barcode_Inner_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Inner_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_Inner_SampleSizeID")) & "'") & ", " & _
                " Barcode_Inner_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Barcode_Inner_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Barcode_Inner_SampleSizeValue"))) & ", " & _
                " Barcode_Inner_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Inner_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_Inner_InspectionResultID")) & "'") & ", " & _
                " Barcode_Inner_Visual = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Inner_Visual")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Inner_Visual")), "'", "''") & "'") & ", " & _
                " Barcode_Inner_Scan = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Inner_Scan")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Inner_Scan")), "'", "''") & "'") & ", "
            ' ------------------------------------------------------------------

            ' ------- Query to Save Unit Details -------------------------------
            strQryUpdate &= " Barcode_Unit_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Unit_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_Unit_SampleSizeID")) & "'") & ", " & _
                " Barcode_Unit_SampleSizeValue = " & IIf(Val(dtQRItemDtl.Rows(0).Item("Barcode_Unit_SampleSizeValue")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("Barcode_Unit_SampleSizeValue"))) & ", " & _
                " Barcode_Unit_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Unit_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("Barcode_Unit_InspectionResultID")) & "'") & ", " & _
                " Barcode_Unit_Visual = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Unit_Visual")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Unit_Visual")), "'", "''") & "'") & ", " & _
                " Barcode_Unit_Scan = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Unit_Scan")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("Barcode_Unit_Scan")), "'", "''") & "'") & ", "
            ' ------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " On-Site Test "
        Public Sub DisplayQRItemDetails_OnSiteTest()
            If Not blnOnSiteTest Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_On_Site")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_On_Site' id='exHdrQRItemDetails_On_Site' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_On_Site" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_On_Site' id='exImgQRItemDetails_On_Site' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_On_Site' name='anctblQRItemDetails_On_Site' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_On_Site" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("On-Site Test")
            If Not IsNothing(dtOnSiteMeasurement) Then If dtOnSiteMeasurement.Rows.Count > 0 Then Response.Write(" [" & Format(dtOnSiteMeasurement.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_On_Site' name='exQRItemDetails_On_Site' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("RESULT</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_On_Site' name='exQRItemDetails_On_Site' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("OnSiteTest_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            Response.Write("<td nowrap width='1%' id='exQRItemDetails_On_Site' name='exQRItemDetails_On_Site' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then
                Response.Write("<a href='javascript:jsOnSiteMe_TestSelect()' class='AncHomePage XXSmall'>Add</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_On_Site" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Measurement Tables ==================================================
            Response.Write("<tr id = 'exQRItemDetails_On_Site' name = 'exQRItemDetails_On_Site' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")
            Response.Write("<table class='MultiListBoxQRItemDetails0_OnSite' id='tblOnSiteMeasurement' " & _
                " onload='LoadHTCOnSiteMeasurement()' width='100%' cellspacing='0' cellpadding='2' width='100%' border='1' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Measurement Table====================================================

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_On_Site' name = 'exQRItemDetails_On_Site' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
            Response.Write("&nbsp;Remarks&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_On_Site' name = 'exQRItemDetails_On_Site' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtOnSiteTest_Remark' name='txtOnSiteTest_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readonly ") & ">" & Trim(dtQRItemDtl.Rows(0).Item("OnSiteTest_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_OnSiteTest() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboOnSiteTest_InspectionResultID'), InspectionResultArray, GetValueObj('hdOnSiteTest_InspectionResultID')); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Build Load HTC Code -------------------------------------
            scScript.Append(" function LoadHTCOnSiteMeasurement() { " & vbNewLine)
            scScript.Append(BuildJScript_QRItemDetails_OnSiteTest_OnLoadHTC() & vbNewLine)
            scScript.Append(" } " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Select OnSite - Test Via Help ---------------------------
            scScript.Append("function jsOnSiteMe_TestSelect() { " & vbNewLine)
            scScript.Append("   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/helps/HelpForm.aspx?HelpNo=277&IdField=hdSelectOnSiteMe_TestID&TextField=hdSelectOnSiteMe_TestDs&SearchOn=&TextAlso=T','_blank','toolbar=no, status, scrollbar, width=360, height=400'); " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- On Site Test Selected via Help --------------------------
            scScript.Append(" function jsOnSiteMe_TestSelected() { " & vbNewLine)
            scScript.Append("   if(IsBlank(GetValue('hdSelectOnSiteMe_TestID'))) return;" & vbNewLine)
            scScript.Append("   var i, jTestID, jTestDs, ObjHdSelID, ObjHdSelDs, ObjHdTestID, ObjTxtTestDs;" & vbNewLine)
            scScript.Append("   ObjHdSelID = GetValueObj('hdSelectOnSiteMe_TestID'); " & vbNewLine)
            scScript.Append("   ObjHdSelDs = GetValueObj('hdSelectOnSiteMe_TestDs');" & vbNewLine)
            scScript.Append("   ObjHdTestID = GetValueObj('hdtxtOnSiteMe_DescrID');" & vbNewLine)
            scScript.Append("   ObjTxtTestDs = GetValueObj('txtOnSiteMe_Descr');" & vbNewLine)
            scScript.Append("   if (IsBlank(ObjHdSelDs.value)) return;" & vbNewLine)

            scScript.Append("   jTestID = ObjHdSelID.value;" & vbNewLine)
            scScript.Append("   jTestDs = ObjHdSelDs.value;" & vbNewLine)
            scScript.Append("   ObjHdSelID.value = '';" & vbNewLine)
            scScript.Append("   ObjHdSelDs.value = '';" & vbNewLine)

            scScript.Append("   if(ObjHdTestID != null) {" & vbNewLine)
            scScript.Append("       if(ObjHdTestID.length == null) {" & vbNewLine)
            scScript.Append("           if(allTrim(ObjHdTestID.value) == allTrim(jTestID) ) {" & vbNewLine)
            scScript.Append("   	                tblOnSiteMeasurement.listIndex=1;" & vbNewLine)
            scScript.Append("   	                ObjTxtTestDs.focus();" & vbNewLine)
            scScript.Append("   	                return false;" & vbNewLine)
            scScript.Append("                   }" & vbNewLine)
            scScript.Append("               }" & vbNewLine)
            scScript.Append("           else {" & vbNewLine)
            scScript.Append("                   for(i=0;i<ObjHdTestID.length;i++) {" & vbNewLine)
            scScript.Append("   		            if(allTrim(ObjHdTestID[i].value) == allTrim(jTestID) ) {" & vbNewLine)
            scScript.Append("   		                tblOnSiteMeasurement.listIndex=i+1;" & vbNewLine)
            scScript.Append("   		                ObjTxtTestDs[i].focus();" & vbNewLine)
            scScript.Append("   		                return false;" & vbNewLine)
            scScript.Append("   		            }" & vbNewLine)
            scScript.Append("                   } // for" & vbNewLine)
            scScript.Append("   	        } " & vbNewLine)
            scScript.Append("   } // ObjHdTestID != null " & vbNewLine)

            scScript.Append("   tblOnSiteMeasurement.addItem(''+jTestID+'|'+jTestDs+'|" & Trim(dtHdr.Rows(0).Item("InspectionLevelID")) & "||0||0','New'+tblOnSiteMeasurement.records); " & vbNewLine)

            scScript.Append("   if (ObjTxtTestDs != null) {" & vbNewLine)
            scScript.Append("       if (ObjTxtTestDs.length != null) " & vbNewLine)
            scScript.Append("              ObjTxtTestDs[ObjTxtTestDs.length-1].focus();" & vbNewLine)
            scScript.Append("          else ObjTxtTestDs.focus();" & vbNewLine)
            scScript.Append("   } // ObjTxtTestDs != null " & vbNewLine)
            scScript.Append("      tblOnSiteMeasurement.listIndex = tblOnSiteMeasurement.records;" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Get Object Values to Save -------------------------------
            scScript.Append("function jsOnSave_OnsiteTest() { " & vbNewLine)
            scScript.Append("   var i, sSaveStr='', oHdRowID, oTxtTestID, oTxtTestDs, oCboInspectionLevel, oCboSampleSizeID, oCboSampleSizeVal, oCboInspResult, oChkRemove; " & vbNewLine)
            scScript.Append("   oHdRowID = GetValueObj('hdOnSiteMe_pRowID'); " & vbNewLine)
            scScript.Append("   oTxtTestID = GetValueObj('hdtxtOnSiteMe_DescrID'); " & vbNewLine)
            scScript.Append("   oTxtTestDs = GetValueObj('txtOnSiteMe_Descr'); " & vbNewLine)
            scScript.Append("   oCboInspectionLevel = GetValueObj('cboOnSiteMe_InspectionLevel'); " & vbNewLine)
            scScript.Append("   oCboSampleSizeID = GetValueObj('cboOnSiteMe_SampleSize'); " & vbNewLine)
            scScript.Append("   otxtSampleSizeVal = GetValueObj('txtOnSiteMe_SampleSizeValue'); " & vbNewLine)
            scScript.Append("   oCboInspResult = GetValueObj('cboOnSiteMe_InspectionResult'); " & vbNewLine)
            scScript.Append("   oChkRemove = GetValueObj('chkOnSiteMe_Remove'); " & vbNewLine)

            scScript.Append("   SetValue('hdSaveOnsiteTest',''); " & vbNewLine)
            scScript.Append("   if(oHdRowID == null) return true;" & vbNewLine)

            scScript.Append("   if(oHdRowID.length == null) {" & vbNewLine)
            scScript.Append("               sSaveStr = oHdRowID.value +'|'+ oTxtTestID.value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtTestDs.value" & vbNewLine)
            scScript.Append("                   +'|'+ oCboInspectionLevel.value +'|'+ oCboSampleSizeID.value" & vbNewLine)
            scScript.Append("                   +'|'+ otxtSampleSizeVal.value +'|'+ oCboInspResult.value" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkRemove.checked) ? '0' : '1');" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("       else {" & vbNewLine)
            scScript.Append("           for(i=0; i < oHdRowID.length; i++) {" & vbNewLine)
            scScript.Append("               sSaveStr += ((sSaveStr=='') ? '' : '~') " & vbNewLine)
            scScript.Append("                   + oHdRowID[i].value +'|'+ oTxtTestID[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtTestDs[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oCboInspectionLevel[i].value +'|'+ oCboSampleSizeID[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ otxtSampleSizeVal[i].value +'|'+ oCboInspResult[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkRemove[i].checked) ? '0' : '1');" & vbNewLine)
            scScript.Append("               } // for " & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("   SetValue('hdSaveOnsiteTest',sSaveStr); " & vbNewLine)
            scScript.Append("   return true; 	 " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------
            Return scScript

        End Function

        Public Function BuildJScript_QRItemDetails_OnSiteTest_OnLoadHTC() As String
            Dim sbScript As New System.Text.StringBuilder
            Dim strRowText As String
            sbScript.Append("" & vbNewLine)

            ' --- Put heading -----------------------------------------------------
            strRowText = "&nbsp;|<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "545" & Chr(34) & ")>Description</a>"
            strRowText &= "|<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")>Inspection<br/>Level</a>"
            strRowText &= "|<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & Chr(34) & ")>Sample<br />Size</a>"
            strRowText &= "|<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>Result</a>|Remove"

            sbScript.Append("tblOnSiteMeasurement.heading = '" & strRowText & "';" & vbNewLine)
            sbScript.Append("tblOnSiteMeasurement.setVars(InspectionLevelArray, SampleSizeIDArray, InspectionResultArray, " & intMode & "," & IIf(blnSampleSizeCode, 1, 0) & ");" & vbNewLine)
            ' ---------------------------------------------------------------

            If dtOnSiteMeasurement IsNot Nothing AndAlso dtOnSiteMeasurement.Rows.Count > 0 Then
                For intLoop = 0 To dtOnSiteMeasurement.Rows.Count - 1
                    strRowText = Trim(dtOnSiteMeasurement.Rows(intLoop).Item("OnSiteTestID")) _
                        & "|" & Replace(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("OnSiteTestDs")), "'", "&#39;") _
                        & "|" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) _
                        & "|" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) _
                        & "|" & Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeValue")) _
                        & "|" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) _
                        & "|0"

                    sbScript.Append("tblOnSiteMeasurement.addItem('" & strRowText & "', '" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("pRowID")) & "');" & vbNewLine)
                    ' ---------------------------------------------------------------
                Next
                'Else : sbScript.Append("jsOn_Site_AddMoreMeasurement(0);" & vbNewLine)
            End If
            Return sbScript.ToString()
        End Function

        Private Sub GetQRItemDetails_OnSiteTest()
            If Not blnOnSiteTest Then Return
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "OnSiteTest_InspectionResultID", Trim(Request("hdOnSiteTest_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "OnSiteTest_Remark", Trim(Request("txtOnSiteTest_Remark")), False)
            ' -----------------------------------------------------------------

            Dim drDetails(), ndrDetails As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Measurement Chart -----------------------------------
            arrRowDetail = Split(Request("hdSaveOnsiteTest"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 8 Then ReDim Preserve arrDetails(7)
                drDetails = dtOnSiteMeasurement.Select("OnSiteTestID = '" & Trim(arrDetails(1)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtOnSiteMeasurement.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("OnSiteTestID") = Trim(arrDetails(1))
                    ndrDetails("OnSiteTestDs") = Trim(arrDetails(2))
                    ndrDetails("InspectionLevelID") = Trim(arrDetails(3))
                    ndrDetails("SampleSizeID") = Trim(arrDetails(4))
                    ndrDetails("SampleSizeValue") = Val(arrDetails(5))
                    ndrDetails("InspectionResultID") = Trim(arrDetails(6))
                    ndrDetails("recEnable") = Val(arrDetails(7))
                    ndrDetails("recDirty") = 1
                    dtOnSiteMeasurement.Rows.Add(ndrDetails)
                Else
                    If Trim(drDetails(0).Item("InspectionLevelID")) <> Trim(arrDetails(3)) _
                            Or Trim(drDetails(0).Item("SampleSizeID")) <> Trim(arrDetails(4)) _
                            Or Val(drDetails(0).Item("SampleSizeValue")) <> Val(arrDetails(5)) _
                            Or Trim(drDetails(0).Item("InspectionResultID")) <> Trim(arrDetails(6)) _
                            Or drDetails(0)("recEnable") <> Val(arrDetails(7)) Then
                        drDetails(0)("InspectionLevelID") = Trim(arrDetails(3))
                        drDetails(0)("SampleSizeID") = Trim(arrDetails(4))
                        drDetails(0)("SampleSizeValue") = Val(arrDetails(5))
                        drDetails(0)("InspectionResultID") = Trim(arrDetails(6))
                        drDetails(0)("recEnable") = Val(arrDetails(7))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_OnSiteTest(ByRef strQryUpdate As String) As Boolean
            If Not blnOnSiteTest Then Return True
            Dim strNewID As String

            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " OnSiteTest_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("OnSiteTest_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("OnSiteTest_InspectionResultID")) & "'") & ", " & _
                " OnSiteTest_Remark = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("OnSiteTest_Remark")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("OnSiteTest_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Save On-site Test Description ---------------------------
            For intLoop = 0 To dtOnSiteMeasurement.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtOnSiteMeasurement.Rows(intLoop).Item("recDirty")) > 0 Then
                    If Trim(dtOnSiteMeasurement.Rows(intLoop).Item("pRowID")) = "" Then
                        If Val(dtOnSiteMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_OnSite_Test")
                            strQry = " INSERT INTO QRPOItemDtl_OnSite_Test (pRowID, LocID, QRHdrID, QRPOItemDtlID, ItemID, ColorID, " & _
                                "       OnSiteTestID, InspectionLevelID, SampleSizeID, SampleSizeValue, InspectionResultID, recEnable, recAddDt, recDt, recUser)  " & _
                                " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRID & "', " & _
                                " " & IIf(Trim(strQRPOItemDtlID) = "", "NULL", "'" & strQRPOItemDtlID & "'") & ",  " & _
                                " " & IIf(Trim(strItemID) = "", "NULL", "'" & strItemID & "'") & ",  " & _
                                " " & IIf(Trim(strColorID) = "", "NULL", "'" & strColorID & "'") & ",  " & _
                                " " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("OnSiteTestID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("OnSiteTestID")) & "'") & ",  " & _
                                " " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) = "" Or Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) = Trim(dtHdr.Rows(0).Item("InspectionLevelID")), "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) & "'") & ",  " & _
                                " " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                 " " & IIf(Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeValue")) <= 0, "NULL", Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeValue"))) & ",  " & _
                                " " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                " 1, getDate(), getdate(),'" & CommonFxn.User.ID & "')"
                        End If
                    Else
                        strNewID = Trim(dtOnSiteMeasurement.Rows(intLoop).Item("pRowID"))
                        If Val(dtOnSiteMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strQry = " UPDATE QRPOItemDtl_OnSite_Test SET " & _
                                "   InspectionLevelID = " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) = "" Or Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) = Trim(dtHdr.Rows(0).Item("InspectionLevelID")), "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) & "'") & ",  " & _
                                "   SampleSizeID = " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                "   SampleSizeValue = " & IIf(Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeValue")) <= 0, "NULL", Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeValue"))) & ",  " & _
                                "   InspectionResultID = " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                                " WHERE pRowID = '" & strNewID & "' "
                        Else
                            strQry = " DELETE QRPOItemDtl_OnSite_Test WHERE pRowID = '" & strNewID & "' "
                        End If
                    End If
                    If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Workmanship - Visual Inspection - DCL - Defect Checklist "
        Public Sub DisplayQRItemDetails_Workmanship()
            If Not blnWorkmanship Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_WorkManShip")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_WorkManShip' id='exHdrQRItemDetails_WorkManShip' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_WorkManShip" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_WorkManShip' id='exImgQRItemDetails_WorkManShip' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_WorkManShip' name='anctblQRItemDetails_WorkManShip' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_WorkManShip" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Workmanship - Visual Inspection")
            Response.Write("</a>&nbsp;</td>")

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("RESULT</a>&nbsp;</td>")

            Response.Write("<td width='2%' colspan='2' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("WorkmanShip_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_WorkManShip" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Inspection Levels ===================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_WorkManShip' id='exQRItemDetails_WorkManShip' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderTop BorderRight questext2 Bold'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("Inspection Level</a>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderTop BorderRight questext2 Bold'>")
            DisplayHTMLCombo("WorkmanShip_QRInspectionLevel", "100px")
            Response.Write("</td>")

            ' ---- Sample Size --------------------------------------------
            Response.Write("<td nowrap width='3%' colspan='3' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' class='questions Bold'>")
            Response.Write("Sample Size</a>&nbsp;</td>")

            Response.Write("<td width='2%' colspan='2' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("WorkmanShip_SampleSizeID", "100px", "CalcPermissibleDefectPoints()")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            Response.Write("<td width='2%' colspan='2' nowrap align='center' valign='middle' class='BorderTop BorderRightSilver'>&nbsp;")
            If intMode <> 0 AndAlso intDefects < 7 AndAlso intDefectListType <= 1 Then
                Response.Write("<a href='javascript:jsWorkmanship_SelectDefectPoint()' class='AncHomePage XXSmall'>Select</a>&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' =======================================================================================

            If intDefects < 7 Then
                ' ================= AQL Levels ==========================================================
                Response.Write("<tr height='24'  name='exQRItemDetails_WorkManShip' id='exQRItemDetails_WorkManShip' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' class='BorderTop BorderRight questext2 Bold'>&nbsp;Defect Types And AQL Applied&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' class='BorderTop BorderRight questext2 Bold'>&nbsp;Critical&nbsp;&nbsp;&nbsp;0&nbsp;&nbsp;&nbsp;</td>")

                ' ---- QL Minor -----------------------------------------------
                Response.Write("<td nowrap width='1%' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ")' class='questions Bold'>")
                Response.Write("Major</a>&nbsp;</td>")

                Response.Write("<td width='1%' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTop BorderRight' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                DisplayHTMLCombo("WorkmanShip_QLMajor", "100px", "CalcPermissibleDefectPoints()")
                Response.Write("</td>")
                ' -------------------------------------------------------------

                ' ---- QL Minor -----------------------------------------------
                Response.Write("<td nowrap width='1%' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ")' class='questions Bold'>")
                Response.Write("Minor</a>&nbsp;</td>")

                Response.Write("<td width='2%' colspan='2' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                DisplayHTMLCombo("WorkmanShip_QLMinor", "100px", "CalcPermissibleDefectPoints()")
                Response.Write("</td>")
                ' -------------------------------------------------------------

                Response.Write("<td width='2%' colspan='2' nowrap align='center' valign='middle' class='BorderTop BorderRightSilver'>&nbsp;")
                If intMode <> 0 And intDefectListType <= 1 Then
                    Response.Write("<a href='javascript:jsWorkmanship_AddMoreDefect(2)' class='AncHomePage XXSmall'>Add</a>")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")
                ' =======================================================================================

                ' ================= Defect Checklist ====================================================
                Response.Write("<tr id = 'exQRItemDetails_WorkManShip' name = 'exQRItemDetails_WorkManShip' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' class='silver'>")
                Response.Write("<table class='MultiListBoxWorkmanShipDefectPoint' id='tblWorkmanshipDefectPoints' ")
                Response.Write("    onload='LoadHTCWorkmanshipDefectPoints()' width='100%' cellspacing='0' cellpadding='2' border='1' borderColor='silver'>")
                Response.Write("</table>")
                Response.Write("</td>")
                Response.Write("</tr>")
                '==============End Measurement Table====================================================
            Else : Response.Write("<tr><td colspan='10' nowrap align='left' class='BorderTop BorderRightSilver BorderLeftSilver'>&nbsp;</td></tr>")
            End If

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_WorkManShip' name = 'exQRItemDetails_WorkManShip' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
            Response.Write("&nbsp;Remarks&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_WorkManShip' name = 'exQRItemDetails_WorkManShip' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtWorkmanShip_Remark' name='txtWorkmanShip_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readonly ") & ">" & Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_Workmanship() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append("   FillCombo(GetValueObj('cboWorkmanShip_InspectionResultID'), InspectionResultArray, GetValueObj('hdWorkmanShip_InspectionResultID')); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboWorkmanShip_QRInspectionLevel'), InspectionLevelArray, GetValueObj('hdWorkmanShip_QRInspectionLevel')); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboWorkmanShip_SampleSizeID'), SampleSizeIDArray, GetValueObj('hdWorkmanShip_SampleSizeID')); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboWorkmanShip_QLMajor'), QLHdrArray, GetValueObj('hdWorkmanShip_QLMajor')); " & vbNewLine)
            scScript.Append("   FillCombo(GetValueObj('cboWorkmanShip_QLMinor'), QLHdrArray, GetValueObj('hdWorkmanShip_QLMinor')); " & vbNewLine)
            ' -----------------------------------------------------------------

            '' ------- Build Load HTC Code -------------------------------------
            scScript.Append(" function LoadHTCWorkmanshipDefectPoints() { " & vbNewLine)
            scScript.Append(BuildJScript_QRItemDetails_WorkmanshipHTC() & vbNewLine)
            scScript.Append(" } " & vbNewLine)
            '' -----------------------------------------------------------------

            '' ------- Add HTC Row ---------------------------------------------
            scScript.Append("function jsWorkmanship_AddMoreDefect(sCallFrom) { " & vbNewLine)
            scScript.Append("   // alert(tblWorkmanshipDefectPoints.records); " & vbNewLine)
            scScript.Append("   tblWorkmanshipDefectPoints.addItem('|||||0|0|0|0||||||','New'+tblWorkmanshipDefectPoints.records," & intMode & ",'0|0|0'," & intDefects & "); " & vbNewLine)
            scScript.Append("   var ObjtxtDefectCode = GetValueObj('txtWorkmanshipDefectPoint_DefectCode'); " & vbNewLine)
            scScript.Append("   if (sCallFrom > 0 && ObjtxtDefectCode != null) { " & vbNewLine)
            scScript.Append("       if (ObjtxtDefectCode.length != null) " & vbNewLine)
            scScript.Append("           ObjtxtDefectCode[ObjtxtDefectCode.length-1].focus(); " & vbNewLine)
            scScript.Append("       else ObjtxtDefectCode.focus(); " & vbNewLine)
            scScript.Append("   }" & vbNewLine)

            scScript.Append("   tblWorkmanshipDefectPoints.listIndex = tblWorkmanshipDefectPoints.records; " & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Select Defect via Help ----------------------------------
            scScript.Append("function jsWorkmanship_SelectDefectPoint() { " & vbNewLine)
            scScript.Append(" var jSearchOn =" & Chr(34) & "DefectMaster.pRowID in (Select DAM.DefectID From DefectApplicableMatrix DAM " & _
                " Where(DAM.DefectID = DefectMaster.pRowID And DAM.recEnable = 1) " & _
                "   And DAM.CategoryID = '" & Trim(dtQRItemHdr.Rows(0).Item("ProdCatgID")) & "'  " & _
                "	And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" & Trim(dtQRItemHdr.Rows(0).Item("ProdSubCatgID")) & "')  " & _
                "	And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" & Trim(dtQRItemHdr.Rows(0).Item("ProdID")) & "')  " & _
                " ) " & Chr(34) & "; " & vbNewLine)
            scScript.Append("   window.open(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/helps/HelpForm.aspx?HelpNo=66&IdField=hdSelectDefectID&TextField=hdSelectDefectDs&SearchOn=" & Chr(34) & "+jSearchOn+" & Chr(34) & "&TextAlso=T" & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "toolbar=no, status, scrollbar, width=360, height=400" & Chr(34) & "); " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Defect Point Selected via Help --------------------------
            scScript.Append(" function jsWorkmanship_DefectPointSelected() { " & vbNewLine)
            scScript.Append("     var i, jDPID, ObjHdSelID, ObjHdSelDs, ObjHdDefID, ObjTxtDefCode;" & vbNewLine)
            scScript.Append("     ObjHdSelID = GetValueObj('hdSelectDefectID'); " & vbNewLine)
            scScript.Append("     ObjHdSelDs = GetValueObj('hdSelectDefectDs');" & vbNewLine)
            scScript.Append("     ObjHdDefID = GetValueObj('hdWorkmanshipDefectPoint_DefectID');" & vbNewLine)
            scScript.Append("     ObjTxtDefCode = GetValueObj('txtWorkmanshipDefectPoint_DefectCode');" & vbNewLine)
            scScript.Append("     if (IsBlank(ObjHdSelDs.value)) return;" & vbNewLine)
            scScript.Append("    jDPID = ObjHdSelID.value;" & vbNewLine)

            scScript.Append("     ObjHdSelID.value = '';" & vbNewLine)
            scScript.Append("     ObjHdSelDs.value = '';" & vbNewLine)

            scScript.Append("     if(ObjHdDefID != null) {" & vbNewLine)
            scScript.Append("     if(ObjHdDefID.length == null) {" & vbNewLine)
            scScript.Append("     if(allTrim(ObjHdDefID.value) == allTrim(jDPID) ) {" & vbNewLine)
            scScript.Append("   	tblWorkmanshipDefectPoints.listIndex=1;" & vbNewLine)
            scScript.Append("   	ObjTxtDefCode.focus();" & vbNewLine)
            scScript.Append("   	return false;" & vbNewLine)
            scScript.Append("       }" & vbNewLine)
            scScript.Append("      }" & vbNewLine)
            scScript.Append("     else {" & vbNewLine)
            scScript.Append("        for(i=0;i<ObjHdDefID.length;i++) {" & vbNewLine)
            scScript.Append("   		if(allTrim(ObjHdDefID[i].value) == allTrim(jDPID) )" & vbNewLine)
            scScript.Append("   		{" & vbNewLine)
            scScript.Append("   		   tblWorkmanshipDefectPoints.listIndex=i+1;" & vbNewLine)
            scScript.Append("   		   ObjTxtDefCode[i].focus();" & vbNewLine)
            scScript.Append("   		   return false;" & vbNewLine)
            scScript.Append("   		}" & vbNewLine)
            scScript.Append("          }" & vbNewLine)
            scScript.Append("   	  } " & vbNewLine)
            scScript.Append("   	}" & vbNewLine)

            scScript.Append("        if(ObjHdDefID != null) {" & vbNewLine)
            scScript.Append("        if(ObjHdDefID.length == null) {" & vbNewLine)
            scScript.Append("   	  if(IsBlank(ObjHdDefID.value)){ " & vbNewLine)
            scScript.Append("   	    if(" & intDefects & "== 1 && !IsBlank(ObjTxtDefCode.value)) return;" & vbNewLine)
            scScript.Append("   	        ObjHdDefID.value = jDPID;" & vbNewLine)
            scScript.Append("   			LoadDefectCodeDetails(0,0);" & vbNewLine)
            scScript.Append("   			return;" & vbNewLine)
            scScript.Append("   		}" & vbNewLine)
            scScript.Append("          }" & vbNewLine)
            scScript.Append("         else {" & vbNewLine)
            scScript.Append("   		if(IsBlank(ObjHdDefID[ObjHdDefID.length-1].value)) { " & vbNewLine)
            scScript.Append("   	    if(" & intDefects & "== 1 && !IsBlank(ObjTxtDefCode[ObjHdDefID.length-1].value)) return;" & vbNewLine)
            scScript.Append("   		ObjHdDefID[ObjHdDefID.length-1].value = jDPID;" & vbNewLine)
            scScript.Append("   		LoadDefectCodeDetails(ObjHdDefID.length-1,0);" & vbNewLine)
            scScript.Append("   		return;" & vbNewLine)
            scScript.Append("   		}" & vbNewLine)
            scScript.Append("         }" & vbNewLine)
            scScript.Append("       }" & vbNewLine)

            scScript.Append("      var jDefectPointString, aCells, jDefectString, jIsDefect='';" & vbNewLine)
            scScript.Append("      jDefectPointString = QRPOItemDtlEntry.GetDefectMasterDetails(jDPID, '" & dtQRItemHdr.Rows(0).Item("ProdCatgID") & "',  " & vbNewLine)
            scScript.Append("          '" & dtQRItemHdr.Rows(0).Item("ProdSubCatgID") & "', '" & dtQRItemHdr.Rows(0).Item("ProdID") & "', 0, " & intDefects & ").value;" & vbNewLine)
            scScript.Append("      aCells = jDefectPointString.split('|');" & vbNewLine)

            scScript.Append("      jDefectString = '|' + aCells[0];" & vbNewLine)
            scScript.Append("      jDefectString += '|' + ( (aCells.length > 1) ? strTrans(allTrim(aCells[1]), " & Chr(34) & "'" & Chr(34) & ", " & Chr(34) & "&#39;" & Chr(34) & ") : " & Chr(34) & Chr(34) & ");" & vbNewLine)
            scScript.Append("      jDefectString += '|' + ( (aCells.length > 2) ? strTrans(allTrim(aCells[2]), " & Chr(34) & "'" & Chr(34) & ", " & Chr(34) & "&#39;" & Chr(34) & ") : " & Chr(34) & Chr(34) & ");" & vbNewLine)
            scScript.Append("      jDefectString += '|' + ( (aCells.length > 3) ? strTrans(allTrim(aCells[3]), " & Chr(34) & "'" & Chr(34) & ", " & Chr(34) & "&#39;" & Chr(34) & ") : " & Chr(34) & Chr(34) & ");" & vbNewLine)

            scScript.Append("      jIsDefect = ((aCells.length > 4) ? aCells[4] : '0');" & vbNewLine)
            scScript.Append("      jIsDefect += '|'+ ( (aCells.length > 5) ? aCells[5] : '0');" & vbNewLine)
            scScript.Append("      jIsDefect += '|'+ ( (aCells.length > 6) ? aCells[6] : '0');" & vbNewLine)

            scScript.Append("      jDefectString += '|' + '|0|0|0|0|+jIsDefect+|';" & vbNewLine)

            scScript.Append("      tblWorkmanshipDefectPoints.addItem(jDefectString,'New'+tblWorkmanshipDefectPoints.records," & intMode & " ,jIsDefect," & intDefects & ");" & vbNewLine)
            scScript.Append("      if (ObjTxtDefCode != null)" & vbNewLine)
            scScript.Append("          if (ObjTxtDefCode.length != null)" & vbNewLine)
            scScript.Append("              ObjTxtDefCode[ObjTxtDefCode.length-1].focus();" & vbNewLine)
            scScript.Append("          else ObjTxtDefCode.focus();" & vbNewLine)
            scScript.Append("      tblWorkmanshipDefectPoints.listIndex = tblWorkmanshipDefectPoints.records;" & vbNewLine)
            scScript.Append("  SetDefectRowVisibility(getInteger(tblWorkmanshipDefectPoints.records)-1);" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- On Defect Point Code Changed ----------------------------
            scScript.Append(" function LoadDefectCodeDetails(jIdx,jCalledFrom) { " & vbNewLine)
            scScript.Append("  var jDefectPointString='', jDefectPointRef, ObjHdDefID, ObjHdDefCode2, ObjTxtDefCode;" & vbNewLine)
            scScript.Append("  ObjHdDefID = GetValueObj('hdWorkmanshipDefectPoint_DefectID');" & vbNewLine)
            scScript.Append("  ObjHdDefCode2 = GetValueObj('hdWorkmanshipDefectPoint_DefectCode2');" & vbNewLine)
            scScript.Append("  ObjTxtDefCode = GetValueObj('txtWorkmanshipDefectPoint_DefectCode');" & vbNewLine)
            scScript.Append("  if(ObjHdDefID == null) return;" & vbNewLine)
            scScript.Append("  if(ObjHdDefID.length == null) {" & vbNewLine)
            scScript.Append("     if(jCalledFrom > 0) {" & vbNewLine)
            scScript.Append("     if(allTrim(ObjTxtDefCode.value) == allTrim(ObjHdDefCode2.value)) return;" & vbNewLine)
            scScript.Append("     jDefectPointRef = ObjTxtDefCode.value;" & vbNewLine)
            scScript.Append("   }" & vbNewLine)
            scScript.Append("   else jDefectPointRef = ObjHdDefID.value;" & vbNewLine)
            scScript.Append("  }" & vbNewLine)
            scScript.Append("  else {" & vbNewLine)
            scScript.Append("     if(jCalledFrom > 0) {" & vbNewLine)
            scScript.Append("     if(allTrim(ObjTxtDefCode[jIdx].value) == allTrim(ObjHdDefCode2[jIdx].value)) return;" & vbNewLine)
            scScript.Append("     jDefectPointRef = ObjTxtDefCode[jIdx].value;" & vbNewLine)
            scScript.Append(" }" & vbNewLine)
            scScript.Append(" else jDefectPointRef = ObjHdDefID[jIdx].value;" & vbNewLine)
            scScript.Append(" }" & vbNewLine)
            scScript.Append("  jDefectPointString = QRPOItemDtlEntry.GetDefectMasterDetails(jDefectPointRef, '" & dtQRItemHdr.Rows(0).Item("ProdCatgID") & "', " & vbNewLine)
            scScript.Append("       '" & dtQRItemHdr.Rows(0).Item("ProdSubCatgID") & "', '" & dtQRItemHdr.Rows(0).Item("ProdID") & "', jCalledFrom, " & intDefects & ").value;" & vbNewLine)
            scScript.Append("  PutDefectData2Row(jIdx, jDefectPointString);" & vbNewLine)
            scScript.Append("  SetDefectRowVisibility(jIdx);" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Set Defect Row Visibility -------------------------------
            scScript.Append("function SetDefectRowVisibility(jIdx) { " & vbNewLine)
            scScript.Append("  var ObjHdDefID, ObjHdDefMsg, ObjtxtDefName;" & vbNewLine)
            scScript.Append("  ObjHdDefID = GetValueObj('hdWorkmanshipDefectPoint_DefectID');" & vbNewLine)
            scScript.Append("  ObjHdDefMsg = GetValueObj('hdWorkmanshipDefectPoint_DefectMessage');" & vbNewLine)
            scScript.Append("  ObjtxtDefName = GetValueObj('txtWorkmanshipDefectPoint_DefectName');" & vbNewLine)
            scScript.Append("  if(ObjHdDefID == null) return;" & vbNewLine)
            scScript.Append("  if(ObjHdDefID.length == null) {" & vbNewLine)
            scScript.Append("      document.all.divWorkmanshipDefectPoint_DefectCodeMessage.style.visibility = ((IsBlank(ObjHdDefID.value) && " & intDefects & " == 1) ? '' : 'hidden');" & vbNewLine)
            scScript.Append("      ObjtxtDefName.readOnly = ((IsBlank(ObjHdDefID.value) && " & intDefects & " == 1) ? false : true); // (!IsBlank(ObjHdDefID.value));" & vbNewLine)
            scScript.Append("      document.all.divWorkmanshipDefectPoint_DefectMessage.style.visibility = ( !IsBlank(ObjHdDefMsg.value) ? '' : 'hidden');" & vbNewLine)
            scScript.Append("      ResetDefectValue(0, 0);" & vbNewLine)
            scScript.Append("      ResetDefectValue(0, 1);" & vbNewLine)
            scScript.Append("      ResetDefectValue(0, 2);" & vbNewLine)
            scScript.Append("      document.all.spnWorkmanshipDefectPoint_Defect0.style.visibility = ( IsBlank(ObjHdDefMsg.value) && getInteger(GetValue('hdWorkmanshipDefectPoint_ChkDefect0')) > 0 ? '' : 'hidden');" & vbNewLine)
            scScript.Append("      document.all.spnWorkmanshipDefectPoint_Defect1.style.visibility = ( IsBlank(ObjHdDefMsg.value) && getInteger(GetValue('hdWorkmanshipDefectPoint_ChkDefect1')) > 0 ? '' : 'hidden');" & vbNewLine)
            scScript.Append("      document.all.spnWorkmanshipDefectPoint_Defect2.style.visibility = ( IsBlank(ObjHdDefMsg.value) && getInteger(GetValue('hdWorkmanshipDefectPoint_ChkDefect2')) > 0 ? '' : 'hidden');" & vbNewLine)
            scScript.Append("     }" & vbNewLine)
            scScript.Append("     else {" & vbNewLine)
            scScript.Append("      document.all.divWorkmanshipDefectPoint_DefectCodeMessage[jIdx].style.visibility = ((IsBlank(ObjHdDefID[jIdx].value) && " & intDefects & " == 1) ? '' : 'hidden');" & vbNewLine)
            scScript.Append("      ObjtxtDefName[jIdx].readOnly = ((IsBlank(ObjHdDefID[jIdx].value) && " & intDefects & " == 1) ? false : true); //(!IsBlank(ObjHdDefID[jIdx].value));" & vbNewLine)
            scScript.Append("      document.all.divWorkmanshipDefectPoint_DefectMessage[jIdx].style.visibility = ( !IsBlank(ObjHdDefMsg[jIdx].value) ? '' : 'hidden');" & vbNewLine)
            scScript.Append("      ResetDefectValue(jIdx, 0);" & vbNewLine)
            scScript.Append("      ResetDefectValue(jIdx, 1);" & vbNewLine)
            scScript.Append("      ResetDefectValue(jIdx, 2);" & vbNewLine)
            scScript.Append("      document.all.spnWorkmanshipDefectPoint_Defect0[jIdx].style.visibility = ( IsBlank(ObjHdDefMsg[jIdx].value) && getInteger(GetValue('hdWorkmanshipDefectPoint_ChkDefect0',jIdx)) > 0 ? '' : 'hidden');" & vbNewLine)
            scScript.Append("      document.all.spnWorkmanshipDefectPoint_Defect1[jIdx].style.visibility = ( IsBlank(ObjHdDefMsg[jIdx].value) && getInteger(GetValue('hdWorkmanshipDefectPoint_ChkDefect1',jIdx)) > 0 ? '' : 'hidden');" & vbNewLine)
            scScript.Append("      document.all.spnWorkmanshipDefectPoint_Defect2[jIdx].style.visibility = ( IsBlank(ObjHdDefMsg[jIdx].value) && getInteger(GetValue('hdWorkmanshipDefectPoint_ChkDefect2',jIdx)) > 0 ? '' : 'hidden');" & vbNewLine)
            scScript.Append("     }" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Reset Defect Row Visibility -----------------------------
            scScript.Append("function ResetDefectValue(jIdx, jCol) { " & vbNewLine)
            scScript.Append(" var objHd, objChk, objCount;" & vbNewLine)
            scScript.Append(" objHd = GetValueObj('hdChkDefect'+jCol);" & vbNewLine)
            scScript.Append(" objChk = GetValueObj('chkDefect'+jCol);" & vbNewLine)
            scScript.Append(" objCount = GetValueObj('txtDefect'+jCol);" & vbNewLine)
            scScript.Append(" if(objHd == null || objChk == null) return;" & vbNewLine)
            scScript.Append(" if(objChk.length == null) {" & vbNewLine)
            scScript.Append("  if(getInteger(objHd.value) < 1) {" & vbNewLine)
            scScript.Append("   objChk.checked = false;" & vbNewLine)
            scScript.Append("   objCount.value = '';" & vbNewLine)
            scScript.Append("      }" & vbNewLine)
            scScript.Append("     }" & vbNewLine)
            scScript.Append("  else {" & vbNewLine)
            scScript.Append("   if(getInteger(objHd[jIdx].value) < 1) {" & vbNewLine)
            scScript.Append("   objChk[jIdx].checked = false;" & vbNewLine)
            scScript.Append("   objCount[jIdx].value = '';" & vbNewLine)
            scScript.Append("      }" & vbNewLine)
            scScript.Append("     }" & vbNewLine)
            scScript.Append(" CalcDefectCount(jIdx, jCol);" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Put Defect Row Data -------------------------------------
            scScript.Append("function PutDefectData2Row(jIdx, sString) { " & vbNewLine)
            scScript.Append(" var aCells = sString.split('|');" & vbNewLine)
            scScript.Append(" var ObjHdDefID,ObjtxtDefCode, ObjtxtDefName, ObjHdDefMsg;" & vbNewLine)
            scScript.Append(" ObjHdDefID = GetValueObj('hdWorkmanshipDefectPoint_DefectID');" & vbNewLine)
            scScript.Append(" ObjHdDefMsg = GetValueObj('hdWorkmanshipDefectPoint_DefectMessage');" & vbNewLine)
            scScript.Append(" ObjtxtDefCode = GetValueObj('txtWorkmanshipDefectPoint_DefectCode');" & vbNewLine)
            scScript.Append(" ObjtxtDefName = GetValueObj('txtWorkmanshipDefectPoint_DefectName');" & vbNewLine)
            scScript.Append(" if(ObjHdDefID == null) return;" & vbNewLine)
            scScript.Append(" if(ObjHdDefID.length == null) {" & vbNewLine)
            scScript.Append("      ObjHdDefID.value = aCells[0];  //  Defect ID" & vbNewLine)
            scScript.Append("      ObjtxtDefCode.value = (aCells.length > 1) ? aCells[1] : '';//  Defect Code" & vbNewLine)
            scScript.Append("      SetValue('hdWorkmanshipDefectPoint_DefectCode2',ObjtxtDefCode.value);  //  Defect Code" & vbNewLine)
            scScript.Append("      ObjtxtDefName.value = (aCells.length > 2) ? aCells[2] : ''; //  Defect Name" & vbNewLine)
            'scScript.Append("      document.all.divWorkmanshipDefectPoint_DefectName.innerHTML = ObjtxtDefName.value;     //  Defect Name" & vbNewLine)
            scScript.Append("      ObjHdDefMsg.value = (aCells.length > 3) ? aCells[3] : '';     //  Defect Message" & vbNewLine)
            scScript.Append("      document.all.divWorkmanshipDefectPoint_DefectMessage.innerHTML = IsBlank(ObjHdDefMsg.value) ? '' : '<br />'+ObjHdDefMsg.value;      //  Defect Message" & vbNewLine)
            scScript.Append("      SetValue('hdWorkmanshipDefectPoint_ChkDefect0', (aCells.length > 4) ? getInteger(aCells[4]) : 0);    //  IsCritical" & vbNewLine)
            scScript.Append("      SetValue('hdWorkmanshipDefectPoint_ChkDefect1', (aCells.length > 5) ? getInteger(aCells[5]) : 0);    //  IsMajor" & vbNewLine)
            scScript.Append("      SetValue('hdWorkmanshipDefectPoint_ChkDefect2', (aCells.length > 6) ? getInteger(aCells[6]) : 0);    //  IsMinor" & vbNewLine)
            scScript.Append("      SetValue('hdWorkmanshipDefectPoint_CriticalType', (aCells.length > 7) ? getInteger(aCells[7]) : 0);    //  CriticalType" & vbNewLine)
            scScript.Append("      SetValue('hdWorkmanshipDefectPoint_MajorType', (aCells.length > 8) ? getInteger(aCells[8]) : 0);    //  MajorType" & vbNewLine)
            scScript.Append("      SetValue('hdWorkmanshipDefectPoint_MinorType', (aCells.length > 9) ? getInteger(aCells[9]) : 0);    //  MinorType" & vbNewLine)
            scScript.Append("     }" & vbNewLine)
            scScript.Append("  else {" & vbNewLine)
            scScript.Append("      ObjHdDefID[jIdx].value = aCells[0];//  Defect ID" & vbNewLine)
            scScript.Append("      ObjtxtDefCode[jIdx].value = (aCells.length > 1) ? aCells[1] : '';     //  Defect Code" & vbNewLine)
            scScript.Append("      SetValueIndex('hdWorkmanshipDefectPoint_DefectCode2',jIdx, ObjtxtDefCode[jIdx].value); //  Defect Code" & vbNewLine)
            scScript.Append("      ObjtxtDefName[jIdx].value = (aCells.length > 2) ? aCells[2] : '';      //  Defect Name" & vbNewLine)
            '  scScript.Append("      document.all.divWorkmanshipDefectPoint_DefectName[jIdx].innerHTML = ObjtxtDefName[jIdx].value;    //  Defect Name" & vbNewLine)
            scScript.Append("      ObjHdDefMsg[jIdx].value = (aCells.length > 3) ? aCells[3] : '';   //  Defect Message" & vbNewLine)
            scScript.Append("      document.all.divWorkmanshipDefectPoint_DefectMessage[jIdx].innerHTML = IsBlank(ObjHdDefMsg[jIdx].value) ? '' : '<br />'+ObjHdDefMsg[jIdx].value;      //  Defect Message" & vbNewLine)
            scScript.Append("      SetValueIndex('hdWorkmanshipDefectPoint_ChkDefect0', jIdx, (aCells.length > 4) ? getInteger(aCells[4]) : 0);    //  IsCritical" & vbNewLine)
            scScript.Append("      SetValueIndex('hdWorkmanshipDefectPoint_ChkDefect1', jIdx, (aCells.length > 5) ? getInteger(aCells[5]) : 0);    //  IsMajor" & vbNewLine)
            scScript.Append("      SetValueIndex('hdWorkmanshipDefectPoint_ChkDefect2', jIdx, (aCells.length > 6) ? getInteger(aCells[6]) : 0);    //  IsMinor" & vbNewLine)
            scScript.Append("      SetValueIndex('hdWorkmanshipDefectPoint_CriticalType', jIdx, (aCells.length > 7) ? getInteger(aCells[7]) : 0);    //  CriticalType" & vbNewLine)
            scScript.Append("      SetValueIndex('hdWorkmanshipDefectPoint_MajorType', jIdx, (aCells.length > 8) ? getInteger(aCells[8]) : 0);    //  MajorType" & vbNewLine)
            scScript.Append("      SetValueIndex('hdWorkmanshipDefectPoint_MinorType', jIdx, (aCells.length > 9) ? getInteger(aCells[9]) : 0);    //  MinorType" & vbNewLine)
            scScript.Append("     }" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- On Defect Checked ---------------------------------------
            scScript.Append("function DefectCountChecked(jIdx, jCol) {" & vbNewLine)
            scScript.Append("   var objChk, objCount;" & vbNewLine)
            scScript.Append("   objChk = GetValueObj('chkWorkmanshipDefectPoint_Defect'+jCol);" & vbNewLine)
            scScript.Append("   objCount =  GetValueObj('txtWorkmanshipDefectPoint_Defect'+jCol);" & vbNewLine)

            scScript.Append("   if(objChk == null) return;" & vbNewLine)

            scScript.Append("   if(objChk.length == null) {" & vbNewLine)
            scScript.Append("               objCount.style.visibility = (objChk.checked ? '' : 'hidden');" & vbNewLine)
            scScript.Append("               objCount.value = (objChk.checked ? '1' : '');" & vbNewLine)
            scScript.Append("               if(objChk.checked) objCount.focus();" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("       else {" & vbNewLine)
            scScript.Append("               objCount[jIdx].style.visibility = (objChk[jIdx].checked ? '' : 'hidden');" & vbNewLine)
            scScript.Append("               objCount[jIdx].value = (objChk[jIdx].checked ? '1' : '');" & vbNewLine)
            scScript.Append("               if(objChk[jIdx].checked) objCount[jIdx].focus();" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("   CalcDefectCount(jIdx, jCol);" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Calculate Permissible Defects ---------------------------
            scScript.Append("function CalcPermissibleDefectPoints() {" & vbNewLine)

            scScript.Append("   SetComboValueByStr('cboWorkmanShip_SampleSizeID', 'hdWorkmanShip_SampleSizeID');" & vbNewLine)
            scScript.Append("   SetComboValueByStr('cboWorkmanShip_QLMajor', 'hdWorkmanShip_QLMajor');" & vbNewLine)
            scScript.Append("   SetComboValueByStr('cboWorkmanShip_QLMinor', 'hdWorkmanShip_QLMinor');" & vbNewLine)

            scScript.Append("   var sSampleSizeID, sQLMajorID, sQLMinorID, oPVal, iVal, sVal, arr;" & vbNewLine)
            scScript.Append("   sSampleSizeID =  GetValue('hdWorkmanShip_SampleSizeID');" & vbNewLine)
            scScript.Append("   sQLMajorID =  GetValue('hdWorkmanShip_QLMajor');" & vbNewLine)
            scScript.Append("   sQLMinorID =  GetValue('hdWorkmanShip_QLMinor');" & vbNewLine)

            scScript.Append("  sVal = QRPOItemDtlEntry.GetPermissibleDefects(sSampleSizeID, sQLMajorID, sQLMinorID).value;" & vbNewLine)
            scScript.Append("  if(sVal == null || IsBlank(sVal)) return;" & vbNewLine)

            scScript.Append("  arr = sVal.split('|');" & vbNewLine)
            scScript.Append("  iVal = getNumeric(arr[0]);" & vbNewLine)
            scScript.Append("  SetValue('txtWorkmanshipDefectPoint_TPermissibleDefects1', iVal);" & vbNewLine)
            scScript.Append("  oPVal = GetValueObj('spnWorkmanshipDefectPoint_TPermissibleDefects1');" & vbNewLine)
            scScript.Append("  if(oPVal != null) oPVal.innerHTML = iVal;" & vbNewLine)

            scScript.Append("  iVal = 0; if(arr.length>1) iVal = getNumeric(arr[1]);" & vbNewLine)
            scScript.Append("  SetValue('txtWorkmanshipDefectPoint_TPermissibleDefects2', iVal);" & vbNewLine)
            scScript.Append("  oPVal = GetValueObj('spnWorkmanshipDefectPoint_TPermissibleDefects2');" & vbNewLine)
            scScript.Append("  if(oPVal != null) oPVal.innerHTML = iVal;" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Calculate Defect Row Totals -----------------------------
            '' scScript.Append("setTimeout( function() {CalcDefectTotal();},500); " & vbNewLine)
            'scScript.Append("function CalcDefectTotal() {" & vbNewLine)
            'scScript.Append("   var i, oVal, oPVal, iVal;" & vbNewLine)
            'scScript.Append("   for(i=0; i<=2; i++) {" & vbNewLine)
            'scScript.Append("       oVal =  GetValueObj('txtWorkmanshipDefectPoint_Defect'+i);" & vbNewLine)
            'scScript.Append("       iVal = CalcArrayTotal(oVal);" & vbNewLine)
            'scScript.Append("       SetValue('txtWorkmanshipDefectPoint_TDefectCount'+i, iVal);" & vbNewLine)
            'scScript.Append("       oPVal = GetValueObj('spnWorkmanshipDefectPoint_TDefectCount'+i);" & vbNewLine)
            'scScript.Append("       if(oPVal != null) oPVal.innerHTML = iVal;" & vbNewLine)
            'scScript.Append("   }" & vbNewLine)
            'scScript.Append("   oVal =  GetValueObj('txtWorkmanshipDefectPoint_DefectT');" & vbNewLine)
            'scScript.Append("   SetValue('txtWorkmanshipDefectPoint_TDefectCountT', CalcArrayTotal(oVal));" & vbNewLine)
            'scScript.Append("}" & vbNewLine)

            scScript.Append("function CalcDefectCount(jIdx, jCol) {" & vbNewLine)
            scScript.Append("   var objChk, objCount, objTxtDefT, iVal;" & vbNewLine)
            scScript.Append("   objChk = GetValueObj('chkWorkmanshipDefectPoint_Defect'+jCol);" & vbNewLine)
            scScript.Append("   objCount =  GetValueObj('txtWorkmanshipDefectPoint_Defect'+jCol);" & vbNewLine)
            scScript.Append("   objTxtDefT =  GetValueObj('txtWorkmanshipDefectPoint_DefectT');" & vbNewLine)
            scScript.Append("   if(objChk == null) return;" & vbNewLine)

            scScript.Append("   // --------- Calculate Horizontal Total -------------" & vbNewLine)
            scScript.Append("   if(objChk.length == null) {" & vbNewLine)
            scScript.Append("               objCount.value = getInteger(objCount.value);" & vbNewLine)
            scScript.Append("               objTxtDefT.value = getInteger(GetValue('txtWorkmanshipDefectPoint_Defect0')) + getInteger(GetValue('txtWorkmanshipDefectPoint_Defect1')) + getInteger(GetValue('txtWorkmanshipDefectPoint_Defect2'))" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("       else {" & vbNewLine)
            scScript.Append("               objCount[jIdx].value = getInteger(objCount[jIdx].value);" & vbNewLine)
            scScript.Append("               objTxtDefT[jIdx].value = getInteger(GetValue('txtWorkmanshipDefectPoint_Defect0',jIdx)) + getInteger(GetValue('txtWorkmanshipDefectPoint_Defect1',jIdx)) + getInteger(GetValue('txtWorkmanshipDefectPoint_Defect2',jIdx))" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("   // --------------------------------------------------" & vbNewLine)

            scScript.Append("   // --------- Calculate Vertical Total ---------------" & vbNewLine)
            scScript.Append("   iVal = CalcArrayTotal(objCount);" & vbNewLine)
            scScript.Append("   oPVal = GetValueObj('txtWorkmanshipDefectPoint_TDefectCount'+jCol);" & vbNewLine)
            scScript.Append("   if(oPVal != null) oPVal.value = iVal;" & vbNewLine)
            scScript.Append("   oPVal = GetValueObj('spnWorkmanshipDefectPoint_TDefectCount'+jCol);" & vbNewLine)
            scScript.Append("   if(oPVal != null) oPVal.innerHTML = iVal;" & vbNewLine)

            scScript.Append("   iVal = CalcArrayTotal(objTxtDefT);" & vbNewLine)
            scScript.Append("   oPVal = GetValueObj('txtWorkmanshipDefectPoint_TDefectCountT');" & vbNewLine)
            scScript.Append("   if(oPVal != null) oPVal.value = iVal;" & vbNewLine)
            scScript.Append("   // --------------------------------------------------" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Get Object Values to Save -------------------------------
            scScript.Append("function jsOnSave_WorkmanshipDefectPoints() { " & vbNewLine)
            scScript.Append("   var i, sSaveStr='', oHdDefectID, oHdRowID, oTxtDefectCode, oTxtDefectName, oHdDefectMessage, oHdChkDefect0, oHdChkDefect1, oHdChkDefect2, oTxtDefect0, oTxtDefect1, oTxtDefect2, oTxtDefectT, oHdCriticalType, oHdMajorType, oHdMinorType, oChkRemove; " & vbNewLine)
            scScript.Append("   oHdDefectID = GetValueObj('hdWorkmanshipDefectPoint_DefectID'); " & vbNewLine)
            scScript.Append("   oHdRowID = GetValueObj('hdWorkmanshipDefectPoint_RowID'); " & vbNewLine)
            scScript.Append("   oTxtDefectCode = GetValueObj('txtWorkmanshipDefectPoint_DefectCode'); " & vbNewLine)
            scScript.Append("   oTxtDefectName = GetValueObj('txtWorkmanshipDefectPoint_DefectName'); " & vbNewLine)
            scScript.Append("   oHdDefectMessage = GetValueObj('hdWorkmanshipDefectPoint_DefectMessage'); " & vbNewLine)
            scScript.Append("   oHdChkDefect0 = GetValueObj('hdWorkmanshipDefectPoint_ChkDefect0'); " & vbNewLine)
            scScript.Append("   oHdChkDefect1 = GetValueObj('hdWorkmanshipDefectPoint_ChkDefect1'); " & vbNewLine)
            scScript.Append("   oHdChkDefect2 = GetValueObj('hdWorkmanshipDefectPoint_ChkDefect2'); " & vbNewLine)
            scScript.Append("   oTxtDefect0 = GetValueObj('txtWorkmanshipDefectPoint_Defect0'); " & vbNewLine)
            scScript.Append("   oTxtDefect1 = GetValueObj('txtWorkmanshipDefectPoint_Defect1'); " & vbNewLine)
            scScript.Append("   oTxtDefect2 = GetValueObj('txtWorkmanshipDefectPoint_Defect2'); " & vbNewLine)
            scScript.Append("   oTxtDefectT = GetValueObj('txtWorkmanshipDefectPoint_DefectT'); " & vbNewLine)
            scScript.Append("   oHdCriticalType = GetValueObj('hdWorkmanshipDefectPoint_CriticalType'); " & vbNewLine)
            scScript.Append("   oHdMajorType = GetValueObj('hdWorkmanshipDefectPoint_MajorType'); " & vbNewLine)
            scScript.Append("   oHdMinorType = GetValueObj('hdWorkmanshipDefectPoint_MinorType'); " & vbNewLine)
            scScript.Append("   oChkRemove = GetValueObj('chkWorkmanshipDefectPoint_Remove'); " & vbNewLine)

            scScript.Append("   SetValue('hdSaveWorkmanshipDefectPoints',''); " & vbNewLine)
            scScript.Append("   if(oHdRowID == null) return true;" & vbNewLine)

            scScript.Append("   if(oHdRowID.length == null) {" & vbNewLine)
            scScript.Append("               sSaveStr = oHdDefectID.value +'|'+ oHdRowID.value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtDefectCode.value +'|'+ oTxtDefectName.value" & vbNewLine)
            scScript.Append("                   +'|'+ oHdDefectMessage.value" & vbNewLine)
            scScript.Append("                   +'|'+ oHdChkDefect0.value +'|'+ oHdChkDefect1.value +'|'+ oHdChkDefect2.value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtDefect0.value +'|'+ oTxtDefect1.value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtDefect2.value +'|'+ oTxtDefectT.value" & vbNewLine)
            scScript.Append("                   +'|'+ oHdCriticalType.value +'|'+ oHdMajorType.value +'|'+ oHdMinorType.value" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkRemove.checked) ? '1' : '0');" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("       else {" & vbNewLine)
            scScript.Append("           for(i=0; i < oHdRowID.length; i++) {" & vbNewLine)
            scScript.Append("               sSaveStr += ((sSaveStr=='') ? '' : '~') " & vbNewLine)
            scScript.Append("                   + oHdDefectID[i].value +'|'+ oHdRowID[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtDefectCode[i].value +'|'+ oTxtDefectName[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oHdDefectMessage[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oHdChkDefect0[i].value +'|'+ oHdChkDefect1[i].value +'|'+ oHdChkDefect2[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtDefect0[i].value +'|'+ oTxtDefect1[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtDefect2[i].value +'|'+ oTxtDefectT[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oHdCriticalType[i].value +'|'+ oHdMajorType[i].value +'|'+ oHdMinorType[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkRemove[i].checked) ? '1' : '0');" & vbNewLine)
            scScript.Append("               } // for " & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("   SetValue('hdSaveWorkmanshipDefectPoints',sSaveStr); " & vbNewLine)
            scScript.Append("   return true; 	 " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            'Response.Write("<input type='hidden' id='hdDummyWorkmanshipDefectPoints' name='hdDummyWorkmanshipDefectPoints' />" & vbNewLine)
            '------------------------------------------------------------------
            Return scScript

        End Function

        Public Function BuildJScript_QRItemDetails_WorkmanshipHTC() As String
            Dim sbScript As New System.Text.StringBuilder
            Dim strRow, strRowID, aPermissibleDefects() As String
            Dim intLoop As Integer

            strRow = "" : strRowID = ""

            ' --- Get Permissible Defects------------------------------------------
            strRow = GetPermissibleDefects(Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_SampleSizeID")), Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QLMajor")), Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QLMinor")))
            aPermissibleDefects = strRow.Split("|")
            If aPermissibleDefects.Length < 2 Then ReDim Preserve aPermissibleDefects(1)
            ' ---------------------------------------------------------------------

            sbScript.Append("" & vbNewLine)
            ' --- Put heading -----------------------------------------------------
            strRow = "S No.|Code" _
                & "|" & IIf(intMode > 0, "<A class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "DEFMAST" & Chr(34) & "," & Chr(34) & "301067000" & Chr(34) & "," & Chr(34) & Chr(34) & ")>Description†</a>", "Description") _
                & "|Critical" _
                    & "<br /><span name=spnWorkmanshipDefectPoint_TDefectCount0 id=spnWorkmanshipDefectPoint_TDefectCount0 class=""questext2 Bold"">" & Format(dtQRItemHdr.Rows(0).Item("CriticalDefect"), "0") & "</span>" _
                    & "&nbsp;/&nbsp;<span name=spnWorkmanshipDefectPoint_TPermissibleDefects0 id=spnWorkmanshipDefectPoint_TPermissibleDefects0 class=""questext2 Bold red"">0</span>" _
                    & "<input type=hidden name=txtWorkmanshipDefectPoint_TDefectCount0 id=txtWorkmanshipDefectPoint_TDefectCount0 value=" & Format(dtQRItemHdr.Rows(0).Item("CriticalDefect"), "0") & " />" _
                    & "<input type=hidden name=txtWorkmanshipDefectPoint_TPermissibleDefects0 id=txtWorkmanshipDefectPoint_TPermissibleDefects0 value=0 />" _
                & "|Major" _
                    & "<br /><span name=spnWorkmanshipDefectPoint_TDefectCount1 id=spnWorkmanshipDefectPoint_TDefectCount1 class=""questext2 Bold"">" & Format(dtQRItemHdr.Rows(0).Item("MajorDefect"), "0") & "</span>" _
                    & "&nbsp;/&nbsp;<span name=spnWorkmanshipDefectPoint_TPermissibleDefects1 id=spnWorkmanshipDefectPoint_TPermissibleDefects1 class=""questext2 Bold red"">" & Format(Val(aPermissibleDefects(0)), "0") & "</span>" _
                    & "<input type=hidden  name=txtWorkmanshipDefectPoint_TDefectCount1 id=txtWorkmanshipDefectPoint_TDefectCount1 value=" & Format(dtQRItemHdr.Rows(0).Item("MajorDefect"), "0") & " />" _
                    & "<input type=hidden name=txtWorkmanshipDefectPoint_TPermissibleDefects1 id=txtWorkmanshipDefectPoint_TPermissibleDefects1 value=" & Format(Val(aPermissibleDefects(0)), "0") & " />" _
                & "|Minor" _
                    & "<br /><span name=spnWorkmanshipDefectPoint_TDefectCount2 id=spnWorkmanshipDefectPoint_TDefectCount2 class=""questext2 Bold"">" & Format(dtQRItemHdr.Rows(0).Item("MinorDefect"), "0") & "</span>" _
                    & "&nbsp;/&nbsp;<span name=spnWorkmanshipDefectPoint_TPermissibleDefects2 id=spnWorkmanshipDefectPoint_TPermissibleDefects2 class=""questext2 Bold red"">" & Format(Val(aPermissibleDefects(1)), "0") & "</span>" _
                    & "<input type=hidden  name=txtWorkmanshipDefectPoint_TDefectCount2 id=txtWorkmanshipDefectPoint_TDefectCount2 value=" & Format(dtQRItemHdr.Rows(0).Item("MinorDefect"), "0") & " />" _
                    & "<input type=hidden name=txtWorkmanshipDefectPoint_TPermissibleDefects2 id=txtWorkmanshipDefectPoint_TPermissibleDefects2 value=" & Format(Val(aPermissibleDefects(1)), "0") & " />" _
                & "|Total<br /><input type=text name=txtWorkmanshipDefectPoint_TDefectCountT id=txtWorkmanshipDefectPoint_TDefectCountT readonly value=" & Format(dtQRItemHdr.Rows(0).Item("TotalDefect"), "0") & " class=""InputNoBorder Questions Bold"" style=""BACKGROUND-COLOR: transparent; TEXT-ALIGN: Center; Width:100%;"" />" _
                & "|Remove"
            sbScript.Append("tblWorkmanshipDefectPoints.heading = '" & strRow & "';" & vbNewLine)
            ' ---------------------------------------------------------------

            For intLoop = 0 To dtDefects.Rows.Count - 1
                strRowID = Trim(dtDefects.Rows(intLoop).Item("pRowID"))
                strRow = "|" & Trim(dtDefects.Rows(intLoop).Item("DefectID")) _
                    & "|" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectCode")), "'", "&#39;") _
                    & "|" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectName")), "'", "&#39;") _
                    & "|" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectMessage")), "'", "&#39;") _
                    & "|" & Format(dtDefects.Rows(intLoop).Item("CriticalDefect"), "0") _
                    & "|" & Format(dtDefects.Rows(intLoop).Item("MajorDefect"), "0") _
                    & "|" & Format(dtDefects.Rows(intLoop).Item("MinorDefect"), "0") _
                    & "|" & Format(dtDefects.Rows(intLoop).Item("TotalDefects"), "0") _
                    & "|" & Format(dtDefects.Rows(intLoop).Item("CriticalType"), "0") _
                    & "|" & Format(dtDefects.Rows(intLoop).Item("MajorType"), "0") _
                    & "|" & Format(dtDefects.Rows(intLoop).Item("MinorType"), "0") _
                    & "|" & Format(dtDefects.Rows(intLoop).Item("recDirty"), "0")
                ' --- Insert Row ------------------------------------------------
                'sbScript.Append("tblWorkmanshipDefectPoints.addItem('" & strRow & "', '" & strRowID & "'," & intMode & ", " _
                '    & "'" & Format(dtDefects.Rows(intLoop).Item("CriticalType"), "0") _
                '    & "|" & Format(dtDefects.Rows(intLoop).Item("MajorType"), "0") _
                '    & "|" & Format(dtDefects.Rows(intLoop).Item("MinorType"), "0") & "' " _
                '    & ");" & vbNewLine)

                sbScript.Append("tblWorkmanshipDefectPoints.addItem('" & strRow & "', '" & strRowID & "'," & intMode & ", " _
                   & "'" & Format(IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "", dtDefects.Rows(intLoop).Item("chkCritical"), dtDefects.Rows(intLoop).Item("CriticalType")), "0") _
                   & "|" & Format(IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "", dtDefects.Rows(intLoop).Item("chkMajor"), dtDefects.Rows(intLoop).Item("MajorType")), "0") _
                   & "|" & Format(IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "", dtDefects.Rows(intLoop).Item("chkMinor"), dtDefects.Rows(intLoop).Item("MinorType")), "0") & "' " _
                   & "," & intDefects & ");" & vbNewLine)
                ' ---------------------------------------------------------------
            Next
            If dtDefects.Rows.Count < 1 Then sbScript.Append("jsWorkmanship_AddMoreDefect(0);" & vbNewLine)
            Return sbScript.ToString()
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPermissibleDefects(ByVal strSampleSizeID As String, ByVal strQLMajorID As String, ByVal strQLMinorID As String) As String
            Dim iMajor, iMinor As Integer
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))

            iMajor = 0 : iMinor = 0
            If Trim(strQLMajorID) <> "" And Trim(strSampleSizeID) <> "" Then
                iMajor = Val(FrontObject.RetrieveInfo("QualityLevelDtl", "QLHdrID = '" & Trim(strQLMajorID) & "' And SampleCode = '" & Trim(strSampleSizeID) & "'", "Accepted"))
            End If
            If Trim(strQLMinorID) <> "" And Trim(strSampleSizeID) <> "" Then
                iMinor = Val(FrontObject.RetrieveInfo("QualityLevelDtl", "QLHdrID = '" & Trim(strQLMinorID) & "' And SampleCode = '" & Trim(strSampleSizeID) & "'", "Accepted"))
            End If

            Return Format(iMajor, "0") & "|" & Format(iMinor, "0")
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetDefectMasterDetails(ByVal strDefectCode As String, ByVal strCatID As String, ByVal strSubCatgID As String, ByVal strProdID As String, Optional ByVal intCodeType As Int16 = 0, Optional ByVal intDefectValue As Int16 = 0) As String
            Dim strRtnVal, strQuery As String
            Dim ds As DataSet

            ' ------- Set Return Value ------------------------------
            ' Defect ID, Defect Code, Defect Name, Defect Message, IsCritical, IsMajor, IsMonor
            strRtnVal = IIf(intCodeType > 0, "", strDefectCode) _
                & "|" & IIf(intCodeType > 0, strDefectCode, "") _
                & "||##ERROR##|0|0|0"
            ' -------------------------------------------------------

            ' ------- Check Blank Code ------------------------------
            If Trim(strDefectCode) = "" Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", "Please specify Defect Code")
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Initialize Variables --------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            ' -------------------------------------------------------

            ' ------- Load Defect Point Details ---------------------
            strQuery = " Select dm.pRowID, dm.Code, dm.DefectName, dm.chkCritical, dm.chkMajor, dm.chkMinor, DM.recEnable, " & _
                " ( Select Count(*) From DefectApplicableMatrix DAM " & _
                "           Where(DAM.DefectID = DM.pRowID And DAM.recEnable = 1) " & _
                "		And DAM.CategoryID = '" & Trim(strCatID) & "'  " & _
                "		And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" & Trim(strSubCatgID) & "')  " & _
                "		And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" & Trim(strProdID) & "')  " & _
                " ) As ProdCount  " & _
                " From DefectMaster DM " & _
                " Where 1=1"
            If intCodeType > 0 Then
                strQuery &= " And dm.Code = '" & Trim(strDefectCode) & "' "
            Else
                strQuery &= " And dm.pRowID = '" & Trim(strDefectCode) & "' "
            End If
            ds = CommonFxn.GetData(strQuery)
            ' -------------------------------------------------------

            ' ------- Invalid Defect Code ---------------------------
            If ds.Tables(0).Rows.Count < 1 Then
                If intCodeType > 0 AndAlso intDefectValue = 1 Then
                    strRtnVal = "|" & Trim(strDefectCode) & "|||1|1|1|1|1|1"
                Else : strRtnVal = Replace(strRtnVal, "##ERROR##", "Defect Code not found")
                End If
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' --- Insert Row ------------------------------------------------
            ' ------- Build String ----------------------------------
            strRtnVal = "" & Trim(ds.Tables(0).Rows(0).Item("pRowID")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("Code"), "'", "&#39;")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("DefectName"), "'", "&#39;")) _
                & "|" & "##ERROR##" _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkCritical"), "0") _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkMajor"), "0") _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkMinor"), "0")
            ' -------------------------------------------------------

            ' ------- Defect Code disabled --------------------------
            If ds.Tables(0).Rows(0).Item("recEnable") < 1 Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", "Defect Code is disabled")
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Defect Code not Applicable --------------------
            If ds.Tables(0).Rows(0).Item("ProdCount") < 1 Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", "Defect Code is not applicable for the Item")
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            strRtnVal = Replace(strRtnVal, "##ERROR##", "")
            Return strRtnVal
        End Function

        Private Sub GetQRItemDetails_Workmanship()
            If Not blnWorkmanship Then Return
            Dim blnDirty As Boolean
            Dim dblCriticalDefect, dblMajorDefect, dblMinorDefect As Double

            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "WorkmanShip_QRInspectionLevel", Trim(Request("hdWorkmanShip_QRInspectionLevel")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "WorkmanShip_InspectionResultID", Trim(Request("hdWorkmanShip_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "WorkmanShip_SampleSizeID", Trim(Request("hdWorkmanShip_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "WorkmanShip_QLMajor", Trim(Request("hdWorkmanShip_QLMajor")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "WorkmanShip_QLMinor", Trim(Request("hdWorkmanShip_QLMinor")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "WorkmanShip_Remark", Trim(Request("txtWorkmanShip_Remark")), False)
            ' -----------------------------------------------------------------

            Dim drDetails(), ndrDetails As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Measurement Chart -----------------------------------
            dblCriticalDefect = 0 : dblMajorDefect = 0 : dblMinorDefect = 0
            arrRowDetail = Split(Request("hdSaveWorkmanshipDefectPoints"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 16 Then ReDim Preserve arrDetails(15)
                drDetails = dtDefects.Select(" pRowID = '" & Trim(arrDetails(1)) & "' And ISNULL(pRowID,'') <>'' ")

                If drDetails.Length < 1 Then
                    ndrDetails = dtDefects.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("DefectID") = Trim(arrDetails(0))
                    ndrDetails("DefectCode") = Trim(arrDetails(2))
                    ndrDetails("DefectName") = Trim(arrDetails(3))
                    ndrDetails("DefectMessage") = Trim(arrDetails(4))
                    ndrDetails("chkCritical") = Val(arrDetails(5))
                    ndrDetails("chkMajor") = Val(arrDetails(6))
                    ndrDetails("chkMinor") = Val(arrDetails(7))
                    ndrDetails("CriticalDefect") = Val(arrDetails(8))
                    ndrDetails("MajorDefect") = Val(arrDetails(9))
                    ndrDetails("MinorDefect") = Val(arrDetails(10))
                    ndrDetails("TotalDefects") = Val(arrDetails(11))
                    ndrDetails("DefectComments") = ""
                    ndrDetails("CriticalType") = Val(arrDetails(12))
                    ndrDetails("MajorType") = Val(arrDetails(13))
                    ndrDetails("MinorType") = Val(arrDetails(14))
                    ndrDetails("RemoveFlag") = Val(arrDetails(15))
                    ndrDetails("recDirty") = 1
                    dtDefects.Rows.Add(ndrDetails)
                Else
                    If drDetails(0).Item("DefectCode") <> Trim(arrDetails(2)) _
                            Or drDetails(0).Item("DefectName") <> Trim(arrDetails(3)) _
                            Or Val(drDetails(0).Item("CriticalDefect")) <> Val(arrDetails(8)) _
                            Or Val(drDetails(0).Item("MajorDefect")) <> Val(arrDetails(9)) _
                            Or Val(drDetails(0).Item("MinorDefect")) <> Val(arrDetails(10)) _
                            Or Val(drDetails(0).Item("TotalDefects")) <> Val(arrDetails(11)) _
                            Or Val(drDetails(0).Item("CriticalType")) <> Val(arrDetails(12)) _
                            Or Val(drDetails(0).Item("MajorType")) <> Val(arrDetails(13)) _
                            Or Val(drDetails(0).Item("MinorType")) <> Val(arrDetails(14)) _
                            Or Val(drDetails(0).Item("RemoveFlag")) <> Val(arrDetails(15)) Then
                        drDetails(0).Item("DefectCode") = Trim(arrDetails(2))
                        drDetails(0).Item("DefectName") = Trim(arrDetails(3))
                        drDetails(0).Item("CriticalDefect") = Val(arrDetails(8))
                        drDetails(0).Item("MajorDefect") = Val(arrDetails(9))
                        drDetails(0).Item("MinorDefect") = Val(arrDetails(10))
                        drDetails(0).Item("TotalDefects") = Val(arrDetails(11))
                        drDetails(0).Item("CriticalType") = Val(arrDetails(12))
                        drDetails(0).Item("MajorType") = Val(arrDetails(13))
                        drDetails(0).Item("MinorType") = Val(arrDetails(14))
                        drDetails(0).Item("RemoveFlag") = Val(arrDetails(15))
                        drDetails(0).Item("recDirty") = 1
                    End If
                End If

                If Val(arrDetails(15)) < 1 Then
                    dblCriticalDefect += Val(arrDetails(8))
                    dblMajorDefect += Val(arrDetails(9))
                    dblMinorDefect += Val(arrDetails(10))
                End If
            Next

            ' ------- GET QR Item Header Values -------------------------------
            blnDirty = False
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "CriticalDefectsAllowed", Val(Request("txtWorkmanshipDefectPoint_TPermissibleDefects0")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MajorDefectsAllowed", Val(Request("txtWorkmanshipDefectPoint_TPermissibleDefects1")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MinorDefectsAllowed", Val(Request("txtWorkmanshipDefectPoint_TPermissibleDefects2")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "CriticalDefect", Val(dblCriticalDefect), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MajorDefect", Val(dblMajorDefect), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MinorDefect", Val(dblMinorDefect), blnDirty)

            'blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "CriticalDefect", Val(Request("txtWorkmanshipDefectPoint_TDefectCount0")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MajorDefect", Val(Request("txtWorkmanshipDefectPoint_TDefectCount1")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MinorDefect", Val(Request("txtWorkmanshipDefectPoint_TDefectCount2")), blnDirty)
            If blnDirty Then dtQRItemHdr.Rows(0).Item("recDirty") = 1
            ' -----------------------------------------------------------------

            '' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_Workmanship(ByRef strQryUpdate As String) As Boolean
            If Not blnWorkmanship Then Return True
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " WorkmanShip_QRInspectionLevel = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QRInspectionLevel")) = "" Or Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QRInspectionLevel")) = Trim(dtHdr.Rows(0).Item("InspectionLevelID")), "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QRInspectionLevel")) & "'") & ", " & _
                " WorkmanShip_QLMajor = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QLMajor")) = "" Or Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QLMajor")) = Trim(dtHdr.Rows(0).Item("QLMajorID")), "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QLMajor")) & "'") & ", " & _
                " WorkmanShip_QLMinor = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QLMinor")) = "" Or Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QLMinor")) = Trim(dtHdr.Rows(0).Item("QLMinorID")), "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_QLMinor")) & "'") & ", " & _
                " WorkmanShip_SampleSizeID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_SampleSizeID")) & "'") & ", " & _
                " WorkmanShip_InspectionResultID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_InspectionResultID")) & "'") & ", " & _
                " WorkmanShip_Remark = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_Remark")) = "", "NULL", "'" & Replace(Trim(dtQRItemDtl.Rows(0).Item("WorkmanShip_Remark")), "'", "''") & "'") & ", "
            Dim strNewID As String

            ' ------- Save Defect Points --------------------------------------
            For intLoop = 0 To dtDefects.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtDefects.Rows(intLoop).Item("recDirty")) > 0 Then
                    If Trim(dtDefects.Rows(intLoop).Item("pRowID")) = "" Then
                        If (blnCheckList Or dtDefects.Rows(intLoop).Item("CriticalDefect") + dtDefects.Rows(intLoop).Item("MajorDefect") + dtDefects.Rows(intLoop).Item("MinorDefect") > 0) _
                                And dtDefects.Rows(intLoop).Item("RemoveFlag") < 1 _
                                And Trim(dtDefects.Rows(intLoop).Item("DefectName")) <> "" Then
                            strNewID = CommonFxn.GenerateNewID("QRAuditBatchDetails")
                            strQry = " INSERT INTO QRAuditBatchDetails (pRowID, LocID, QRHdrID, QRPOItemDtlRowId, ItemID, ColorID, " & _
                                "       DefectID, DefectCode, DefectName, DefectDescription, " & _
                                "       CriticalDefect, MajorDefect, MinorDefect, CriticalType, MajorType, MinorType, DefectComments, " & _
                                "       recAdddt, recDt, recAddUser, recUser) " & _
                                " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRID & "', " & _
                                "   " & IIf(Trim(strQRPOItemDtlID) = "", "NULL", "'" & strQRPOItemDtlID & "'") & ",  " & _
                                "   " & IIf(Trim(strItemID) = "", "NULL", "'" & strItemID & "'") & ",  " & _
                                "   " & IIf(Trim(strColorID) = "", "NULL", "'" & strColorID & "'") & ",  " & _
                                "   '" & Trim(dtDefects.Rows(intLoop).Item("DefectID")) & "', " & _
                                "   '" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectCode")), "'", "''") & "', " & _
                                "   '" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectName")), "'", "''") & "', " & _
                                "   '" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectName")), "'", "''") & "', " & _
                                "   " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalDefect"))) & "," & _
                                "   " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorDefect"))) & "," & _
                                "   " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorDefect"))) & "," & _
                                "   " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalType"))) & "," & _
                                "   " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorType"))) & "," & _
                                "   " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorType"))) & "," & _
                                " '" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectComments")), "'", "''") & "', " & _
                                " getdate(), getdate(),'" & Trim(CommonFxn.User.ID) & "','" & Trim(CommonFxn.User.ID) & "')"
                        End If
                    Else
                        strNewID = Trim(dtDefects.Rows(intLoop).Item("pRowID"))
                        If (blnCheckList Or dtDefects.Rows(intLoop).Item("CriticalDefect") + dtDefects.Rows(intLoop).Item("MajorDefect") + dtDefects.Rows(intLoop).Item("MinorDefect") > 0) _
                                And dtDefects.Rows(intLoop).Item("RemoveFlag") < 1 _
                                And Trim(dtDefects.Rows(intLoop).Item("DefectName")) <> "" Then
                            strQry = " UPDATE QRAuditBatchDetails SET " & _
                                " DefectCode = " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectCode")) = "", "DefectCode", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectCode")), "'", "''")) & "', " & _
                                " DefectName = " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectName")) = "", "DefectName", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectName")), "'", "''")) & "', " & _
                                " CriticalDefect = " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalDefect"))) & "," & _
                                " MajorDefect = " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorDefect"))) & "," & _
                                " MinorDefect = " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorDefect"))) & "," & _
                                " CriticalType = " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalType"))) & "," & _
                                " MajorType = " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorType"))) & "," & _
                                " MinorType = " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorType"))) & "," & _
                                " DefectComments = '" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectComments")), "'", "''") & "', " & _
                                " recDt = getdate(), recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                                " WHERE pRowID = '" & strNewID & "' "
                        Else
                            strQry = " DELETE QRAuditBatchDetails WHERE pRowID = '" & strNewID & "' "
                        End If
                    End If
                    If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Sample Purpose "
        Public Sub DisplayQRItemDetails_SamplePurpose()
            If Not blnSamplePurpose Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_SamplePurpose")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_SamplePurpose' id='exHdrQRItemDetails_SamplePurpose' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='400px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_SamplePurpose" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_SamplePurpose' id='exImgQRItemDetails_SamplePurpose' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_SamplePurpose' name='anctblQRItemDetails_SamplePurpose' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_SamplePurpose" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Sample Collected During Inspection")
            If Not IsNothing(dtSamplePurpose) Then If dtSamplePurpose.Rows.Count > 0 Then Response.Write(" [" & Format(dtSamplePurpose.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            Response.Write("<td nowrap width='1%' id='exQRItemDetails_SamplePurpose' name='exQRItemDetails_SamplePurpose' align='right' valign='middle' " _
                & " class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then
                Response.Write("<a href='javascript:jsSamplePurposeSelect()' class='AncHomePage XXSmall'>Add</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_SamplePurpose" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Sample Purpose  =====================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_SamplePurpose' id='exQRItemDetails_SamplePurpose' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' class='silver'>")
            Response.Write("<table class='MultiListBoxSamplePurpose' id='tblSamplePurpose' " & _
                " onload='LoadHTCSamplePurpose()' width='100%' cellspacing='0' cellpadding='2' width='100%' border='1' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '=======================================================================================
            Response.Write("<tr>")
            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_SamplePurpose() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Build Load HTC Code -------------------------------------
            scScript.Append(" function LoadHTCSamplePurpose() { " & vbNewLine)
            scScript.Append(BuildJScript_SamplePurpose_OnLoadHTC() & vbNewLine)
            scScript.Append(" } " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Select Sample Purpose -----------------------------------
            scScript.Append("function jsSamplePurposeSelect() { " & vbNewLine)
            scScript.Append("   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/helps/HelpForm.aspx?HelpNo=275&IdField=hdSelectSamplePurposeID&TextField=hdSelectSamplePurposeDs&SearchOn=&TextAlso=T','_blank','toolbar=no, status, scrollbar, width=360, height=400'); " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Sample Purpose Selected via Help ------------------------
            scScript.Append(" function jsSamplePurposeSelected() { " & vbNewLine)
            scScript.Append("   if(IsBlank(GetValue('hdSelectSamplePurposeID'))) return;" & vbNewLine)
            scScript.Append("   var i, jSamplePurposeID, jSamplePurposeDs, ObjHdSelID, ObjHdSelDs, ObjHdSamplePurposeID, ObjTxtSamplePurposeDs;" & vbNewLine)
            scScript.Append("   ObjHdSelID = GetValueObj('hdSelectSamplePurposeID'); " & vbNewLine)
            scScript.Append("   ObjHdSelDs = GetValueObj('hdSelectSamplePurposeDs');" & vbNewLine)
            scScript.Append("   ObjHdSamplePurposeID = GetValueObj('hdSamplePurpose_SamplePurposeID');" & vbNewLine)
            scScript.Append("   ObjTxtSamplePurposeDs = GetValueObj('txtSamplePurpose_SamplePurposeDs');" & vbNewLine)
            scScript.Append("   if (IsBlank(ObjHdSelDs.value)) return;" & vbNewLine)

            scScript.Append("   jSamplePurposeID = ObjHdSelID.value;" & vbNewLine)
            scScript.Append("   jSamplePurposeDs = ObjHdSelDs.value;" & vbNewLine)
            scScript.Append("   ObjHdSelID.value = '';" & vbNewLine)
            scScript.Append("   ObjHdSelDs.value = '';" & vbNewLine)

            scScript.Append("   if(ObjHdSamplePurposeID != null) {" & vbNewLine)
            scScript.Append("       if(ObjHdSamplePurposeID.length == null) {" & vbNewLine)
            scScript.Append("           if(allTrim(ObjHdSamplePurposeID.value) == allTrim(jSamplePurposeID) ) {" & vbNewLine)
            scScript.Append("   	                tblSamplePurpose.listIndex=1;" & vbNewLine)
            scScript.Append("   	                ObjTxtSamplePurposeDs.focus();" & vbNewLine)
            scScript.Append("   	                return false;" & vbNewLine)
            scScript.Append("                   }" & vbNewLine)
            scScript.Append("               }" & vbNewLine)
            scScript.Append("           else {" & vbNewLine)
            scScript.Append("                   for(i=0;i<ObjHdSamplePurposeID.length;i++) {" & vbNewLine)
            scScript.Append("   		            if(allTrim(ObjHdSamplePurposeID[i].value) == allTrim(jSamplePurposeID) ) {" & vbNewLine)
            scScript.Append("   		                tblSamplePurpose.listIndex=i+1;" & vbNewLine)
            scScript.Append("   		                ObjTxtSamplePurposeDs[i].focus();" & vbNewLine)
            scScript.Append("   		                return false;" & vbNewLine)
            scScript.Append("   		            }" & vbNewLine)
            scScript.Append("                   } // for" & vbNewLine)
            scScript.Append("   	        } " & vbNewLine)
            scScript.Append("   } // ObjHdSamplePurposeID != null " & vbNewLine)

            scScript.Append(" tblSamplePurpose.addItem(''+jSamplePurposeID+'|'+jSamplePurposeDs+'|0|0', 'New'+tblSamplePurpose.records, " & intMode & "); " & vbNewLine)
            scScript.Append("   if (ObjTxtSamplePurposeDs != null) {" & vbNewLine)
            scScript.Append("       if (ObjTxtSamplePurposeDs.length != null) " & vbNewLine)
            scScript.Append("              ObjTxtSamplePurposeDs[ObjTxtSamplePurposeDs.length-1].focus();" & vbNewLine)
            scScript.Append("          else ObjTxtSamplePurposeDs.focus();" & vbNewLine)
            scScript.Append("   } // ObjTxtTestDs != null " & vbNewLine)
            scScript.Append("   tblSamplePurpose.listIndex = tblSamplePurpose.records;" & vbNewLine)
            scScript.Append("}" & vbNewLine)

            ' -----------------------------------------------------------------

            ' ------- Get Object Values to Save -------------------------------
            scScript.Append("function jsOnSave_SamplePurpose() { " & vbNewLine)
            scScript.Append("   var i, sSaveStr='', oHdRowID, oHdSamplePurposeID, otxtSamplePurposeDs, otxtSampleNumber, oChkRemove; " & vbNewLine)
            scScript.Append("   oHdRowID = GetValueObj('hdSamplePurpose_pRowID'); " & vbNewLine)
            scScript.Append("   oHdSamplePurposeID = GetValueObj('hdSamplePurpose_SamplePurposeID'); " & vbNewLine)
            scScript.Append("   otxtSamplePurposeDs = GetValueObj('txtSamplePurpose_SamplePurposeDs'); " & vbNewLine)
            scScript.Append("   otxtSampleNumber = GetValueObj('txtSamplePurpose_SampleNumber'); " & vbNewLine)
            scScript.Append("   oChkRemove = GetValueObj('chkSamplePurpose_Remove'); " & vbNewLine)

            scScript.Append("   SetValue('hdSaveSamplePurpose',''); " & vbNewLine)
            scScript.Append("   if(oHdRowID == null) return true;" & vbNewLine)

            scScript.Append("   if(oHdRowID.length == null) {" & vbNewLine)
            scScript.Append("               sSaveStr = oHdRowID.value " & vbNewLine)
            scScript.Append("                   +'|'+ oHdSamplePurposeID.value" & vbNewLine)
            scScript.Append("                   +'|'+ otxtSamplePurposeDs.value" & vbNewLine)
            scScript.Append("                   +'|'+ getNumeric(otxtSampleNumber.value)" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkRemove.checked) ? '0' : '1');" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("       else {" & vbNewLine)
            scScript.Append("           for(i=0; i < oHdRowID.length; i++) {" & vbNewLine)
            scScript.Append("            sSaveStr += ((sSaveStr=='') ? '' : '~') + oHdRowID[i].value " & vbNewLine)
            scScript.Append("                   +'|'+ oHdSamplePurposeID[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ otxtSamplePurposeDs[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ getNumeric(otxtSampleNumber[i].value)" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkRemove[i].checked) ? '0' : '1');" & vbNewLine)
            scScript.Append("               } // for " & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("   SetValue('hdSaveSamplePurpose',sSaveStr); " & vbNewLine)
            scScript.Append("   return true; 	 " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------
            Return scScript
        End Function

        Public Function BuildJScript_SamplePurpose_OnLoadHTC() As String
            Dim sbScript As New System.Text.StringBuilder
            Dim strRowText As String
            sbScript.Append("" & vbNewLine)

            ' --- Put heading -----------------------------------------------------
            strRowText = "&nbsp;|<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "540" & Chr(34) & ")>Purpose</a>"
            strRowText &= "|Number of Samples|Remove"

            sbScript.Append("tblSamplePurpose.heading = '" & strRowText & "';" & vbNewLine)
            ' ---------------------------------------------------------------

            If dtSamplePurpose IsNot Nothing AndAlso dtSamplePurpose.Rows.Count > 0 Then
                For intLoop = 0 To dtSamplePurpose.Rows.Count - 1
                    strRowText = Trim(dtSamplePurpose.Rows(intLoop).Item("SamplePurposeID")) _
                        & "|" & Replace(Trim(dtSamplePurpose.Rows(intLoop).Item("SamplePurposeDs")), "'", "&#39;") _
                        & "|" & Format(Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")), "0") _
                        & "|0"

                    sbScript.Append("tblSamplePurpose.addItem('" & strRowText & "', '" & Trim(dtSamplePurpose.Rows(intLoop).Item("pRowID")) & "', " & intMode & ");" & vbNewLine)
                    ' ---------------------------------------------------------------
                Next
            End If
            Return sbScript.ToString()
        End Function

        Private Sub GetQRItemDetails_SamplePurpose()
            If Not blnSamplePurpose Then Return
            Dim drDetails(), ndrDetails As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Measurement Chart -----------------------------------
            arrRowDetail = Split(Request("hdSaveSamplePurpose"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 5 Then ReDim Preserve arrDetails(4)
                drDetails = dtSamplePurpose.Select("SamplePurposeID = '" & Trim(arrDetails(1)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtSamplePurpose.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("SamplePurposeID") = Trim(arrDetails(1))
                    ndrDetails("SamplePurposeDs") = Trim(arrDetails(2))
                    ndrDetails("SampleNumber") = Val(arrDetails(3))
                    ndrDetails("recEnable") = Val(arrDetails(4))
                    ndrDetails("recDirty") = 1
                    dtSamplePurpose.Rows.Add(ndrDetails)
                Else
                    If Val(drDetails(0).Item("SampleNumber")) <> Val(arrDetails(3)) _
                            Or drDetails(0)("recEnable") <> Val(arrDetails(4)) Then
                        drDetails(0)("SampleNumber") = Val(arrDetails(3))
                        drDetails(0)("recEnable") = Val(arrDetails(4))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_SamplePurpose(ByRef strQryUpdate As String) As Boolean
            If Not blnSamplePurpose Then Return True
            Dim strNewID As String
            ' ------- Query to Save Header Details ----------------------------
            ' strQryUpdate &= ""
            ' -----------------------------------------------------------------
            ' ------- Save Sample Purpose Details -----------------------------
            For intLoop = 0 To dtSamplePurpose.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtSamplePurpose.Rows(intLoop).Item("recDirty")) > 0 Then
                    If Trim(dtSamplePurpose.Rows(intLoop).Item("pRowID")) = "" Then
                        If Val(dtSamplePurpose.Rows(intLoop).Item("recEnable")) > 0 And Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")) > 0 Then
                            strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_Sample_Purpose")
                            strQry = " INSERT INTO QRPOItemDtl_Sample_Purpose (pRowID, LocID, QRHdrID, QRPOItemDtlID, ItemID, ColorID, " & _
                                "       SamplePurposeID, SampleNumber, recEnable, recAddDt, recDt, recUser)  " & _
                                " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRID & "', " & _
                                " " & IIf(Trim(strQRPOItemDtlID) = "", "NULL", "'" & strQRPOItemDtlID & "'") & ",  " & _
                                " " & IIf(Trim(strItemID) = "", "NULL", "'" & strItemID & "'") & ",  " & _
                                " " & IIf(Trim(strColorID) = "", "NULL", "'" & strColorID & "'") & ",  " & _
                                " " & IIf(Trim(dtSamplePurpose.Rows(intLoop).Item("SamplePurposeID")) = "", "NULL", "'" & Trim(dtSamplePurpose.Rows(intLoop).Item("SamplePurposeID")) & "'") & ",  " & _
                                " " & Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")) & ", " & _
                                " 1, getDate(), getdate(),'" & CommonFxn.User.ID & "')"
                        End If
                    Else
                        strNewID = Trim(dtSamplePurpose.Rows(intLoop).Item("pRowID"))
                        If Val(dtSamplePurpose.Rows(intLoop).Item("recEnable")) > 0 And Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")) > 0 Then
                            strQry = " UPDATE QRPOItemDtl_Sample_Purpose SET " & _
                                "   SampleNumber = " & Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")) & ", " & _
                                "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                                " WHERE pRowID = '" & strNewID & "' "
                        Else
                            strQry = " DELETE QRPOItemDtl_Sample_Purpose WHERE pRowID = '" & strNewID & "' "
                        End If
                    End If
                    If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Item Measurement "
        Public Sub DisplayQRItemDetails_ItemMeasurement()
            If Not blnItemMeasurement Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_ItemMeasurement")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_ItemMeasurement' id='exHdrQRItemDetails_ItemMeasurement' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_ItemMeasurement" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_ItemMeasurement' id='exImgQRItemDetails_ItemMeasurement' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_ItemMeasurement' name='anctblQRItemDetails_ItemMeasurement' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_ItemMeasurement" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Item Measurement")
            If Not IsNothing(dtItemMeasurement) Then If dtItemMeasurement.Rows.Count > 0 Then Response.Write(" [" & Format(dtItemMeasurement.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            Response.Write("<td nowrap width='1%' id='exQRItemDetails_ItemMeasurement' name='exQRItemDetails_ItemMeasurement' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then
                Response.Write("<a href='javascript:jsAddMoreItemMeasurement(2)' class='AncHomePage XXSmall'>Add</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_ItemMeasurement" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Item Measurement Tables =============================================
            Response.Write("<tr id = 'exQRItemDetails_ItemMeasurement' name = 'exQRItemDetails_ItemMeasurement' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")
            Response.Write("<table class='MultiListBoxItemMeasurement' id='tblItemMeasurement' " & _
                " onload='LoadHTCItemMeasurement()' width='100%' cellspacing='0' cellpadding='2' width='100%' border='1' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Item Measurement Table=================================================

            Response.Write("<tr>")
            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_ItemMeasurement() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Build Load HTC Code -------------------------------------
            scScript.Append(" function LoadHTCItemMeasurement() { " & vbNewLine)
            scScript.Append(BuildJScript_QRItemDetails_ItemMeasurement_OnLoadHTC() & vbNewLine)
            scScript.Append(" } " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Add HTC Row ---------------------------------------------
            scScript.Append("function jsAddMoreItemMeasurement(sCallFrom) { " & vbNewLine)
            scScript.Append("   tblItemMeasurement.addItem('||0|||0','New'+tblItemMeasurement.records); " & vbNewLine)
            scScript.Append("   var objtxtItemMeasurement_Descr, oCboSampleSize, otxtSampleSizeVal, oTxtFinding, oCboInspResult; " & vbNewLine)
            scScript.Append("   objtxtItemMeasurement_Descr = GetValueObj('txtItemMeasurement_Descr'); " & vbNewLine)
            scScript.Append("   oCboSampleSize = GetValueObj('cboItemMeasurement_SampleSize'); " & vbNewLine)
            scScript.Append("   otxtSampleSizeVal = GetValueObj('txtItemMeasurement_SampleSizeValue'); " & vbNewLine)
            scScript.Append("   oTxtFinding = GetValueObj('txtItemMeasurement_Finding'); " & vbNewLine)
            scScript.Append("   oCboInspResult = GetValueObj('cboItemMeasurement_InspectionResult'); " & vbNewLine)

            scScript.Append("   if (sCallFrom > 0 && objtxtItemMeasurement_Descr != null) { " & vbNewLine)
            scScript.Append("       if (objtxtItemMeasurement_Descr.length != null) { " & vbNewLine)
            scScript.Append("           objtxtItemMeasurement_Descr[objtxtItemMeasurement_Descr.length-1].value = objtxtItemMeasurement_Descr[objtxtItemMeasurement_Descr.length-2].value; " & vbNewLine)
            scScript.Append("           oCboSampleSize[oCboSampleSize.length-1].selectedIndex = oCboSampleSize[oCboSampleSize.length-2].selectedIndex; " & vbNewLine)
            scScript.Append("           otxtSampleSizeVal[otxtSampleSizeVal.length-1].value = otxtSampleSizeVal[otxtSampleSizeVal.length-2].value; " & vbNewLine)
            scScript.Append("           oTxtFinding[oTxtFinding.length-1].value = oTxtFinding[oTxtFinding.length-2].value; " & vbNewLine)
            scScript.Append("           oCboInspResult[oCboInspResult.length-1].selectedIndex  = oCboInspResult[oCboInspResult.length-2].selectedIndex ; " & vbNewLine)
            scScript.Append("           jsChangeSampleSize('ItemMeasurement_SampleSize', 'ItemMeasurement_SampleSizeValue', oTxtFinding.length-1); " & vbNewLine)
            scScript.Append("           objtxtItemMeasurement_Descr[objtxtItemMeasurement_Descr.length-1].focus(); }" & vbNewLine)
            scScript.Append("       else { objtxtItemMeasurement_Descr.focus(); }" & vbNewLine)
            scScript.Append("   }" & vbNewLine)

            scScript.Append("   tblItemMeasurement.listIndex = tblItemMeasurement.records; " & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Get Object Values to Save -------------------------------
            scScript.Append("function jsOnSave_ItemMeasurement() { " & vbNewLine)
            scScript.Append("   var i, sSaveStr='', oHdRowID, oTxtItemMeasurementDescr, oCboSampleSizeID, otxtSampleSizeVal, oTxtFinding, oCboInspResult, oChkRemove; " & vbNewLine)
            scScript.Append("   oHdRowID = GetValueObj('hdItemMeasurement_pRowID'); " & vbNewLine)
            scScript.Append("   oTxtItemMeasurementDescr = GetValueObj('txtItemMeasurement_Descr'); " & vbNewLine)
            scScript.Append("   oCboSampleSizeID = GetValueObj('cboItemMeasurement_SampleSize'); " & vbNewLine)
            scScript.Append("   otxtSampleSizeVal = GetValueObj('txtItemMeasurement_SampleSizeValue'); " & vbNewLine)
            scScript.Append("   oTxtFinding = GetValueObj('txtItemMeasurement_Finding'); " & vbNewLine)
            scScript.Append("   oCboInspResult = GetValueObj('cboItemMeasurement_InspectionResult'); " & vbNewLine)
            scScript.Append("   oChkRemove = GetValueObj('chkItemMeasurement_Remove'); " & vbNewLine)

            scScript.Append("   SetValue('hdSaveItemMeasurement',''); " & vbNewLine)
            scScript.Append("   if(oHdRowID == null) return true;" & vbNewLine)

            scScript.Append("   if(oHdRowID.length == null) {" & vbNewLine)
            scScript.Append("               sSaveStr = oHdRowID.value +'|'+ oTxtItemMeasurementDescr.value" & vbNewLine)
            scScript.Append("                   +'|'+ oCboSampleSizeID.value +'|'+ otxtSampleSizeVal.value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtFinding.value +'|'+ oCboInspResult.value" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkRemove.checked) ? '0' : '1');" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("       else {" & vbNewLine)
            scScript.Append("           for(i=0; i < oHdRowID.length; i++) {" & vbNewLine)
            scScript.Append("               sSaveStr += ((sSaveStr=='') ? '' : '~') " & vbNewLine)
            scScript.Append("                   + oHdRowID[i].value +'|'+ oTxtItemMeasurementDescr[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oCboSampleSizeID[i].value +'|'+ otxtSampleSizeVal[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ oTxtFinding[i].value +'|'+ oCboInspResult[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkRemove[i].checked) ? '0' : '1');" & vbNewLine)
            scScript.Append("               } // for " & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("   SetValue('hdSaveItemMeasurement',sSaveStr); " & vbNewLine)
            scScript.Append("   return true; 	 " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------
            Return scScript

        End Function

        Public Function BuildJScript_QRItemDetails_ItemMeasurement_OnLoadHTC() As String
            Dim sbScript As New System.Text.StringBuilder
            Dim strRowText As String
            sbScript.Append("" & vbNewLine)

            ' --- Put heading -----------------------------------------------------
            strRowText = "Sr.<br/>No.|Description"
            strRowText &= "|<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & Chr(34) & ")>Sample<br />Size</a>"
            strRowText &= "|Finding"
            strRowText &= "|<a class=AncHomePage href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>Result</a>|Remove"

            sbScript.Append("tblItemMeasurement.heading = '" & strRowText & "';" & vbNewLine)
            sbScript.Append("tblItemMeasurement.setVars(SampleSizeIDArray, InspectionResultArray, " & intMode & "," & IIf(blnSampleSizeCode, 1, 0) & ");" & vbNewLine)
            ' ---------------------------------------------------------------

            If dtItemMeasurement IsNot Nothing AndAlso dtItemMeasurement.Rows.Count > 0 Then
                For intLoop = 0 To dtItemMeasurement.Rows.Count - 1
                    strRowText = Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")), "'", "&#39;") _
                        & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) _
                        & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeValue")) _
                              & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")) _
                        & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) _
                        & "|0"

                    sbScript.Append("tblItemMeasurement.addItem('" & strRowText & "', '" & Trim(dtItemMeasurement.Rows(intLoop).Item("pRowID")) & "');" & vbNewLine)
                    ' ---------------------------------------------------------------
                Next
            Else : sbScript.Append("jsAddMoreItemMeasurement(0);" & vbNewLine)
            End If
            Return sbScript.ToString()
        End Function

        Private Sub GetQRItemDetails_ItemMeasurement()
            If Not blnItemMeasurement Then Return

            Dim drDetails(), ndrDetails As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Measurement Chart -----------------------------------
            arrRowDetail = Split(Request("hdSaveItemMeasurement"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 7 Then ReDim Preserve arrDetails(6)
                drDetails = dtItemMeasurement.Select("pRowId = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtItemMeasurement.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("ItemMeasurementDescr") = Trim(arrDetails(1))
                    ndrDetails("SampleSizeID") = Trim(arrDetails(2))
                    ndrDetails("SampleSizeValue") = Val(arrDetails(3))
                    ndrDetails("Finding") = Trim(arrDetails(4))
                    ndrDetails("InspectionResultID") = Trim(arrDetails(5))
                    ndrDetails("recEnable") = Val(arrDetails(6))
                    ndrDetails("recDirty") = 1
                    dtItemMeasurement.Rows.Add(ndrDetails)
                Else
                    If Trim(drDetails(0).Item("ItemMeasurementDescr")) <> Trim(arrDetails(1)) _
                            Or Trim(drDetails(0).Item("SampleSizeID")) <> Trim(arrDetails(2)) _
                            Or Val(drDetails(0).Item("SampleSizeValue")) <> Val(arrDetails(3)) _
                            Or Trim(drDetails(0).Item("Finding")) <> Trim(arrDetails(4)) _
                            Or Trim(drDetails(0).Item("InspectionResultID")) <> Trim(arrDetails(5)) _
                            Or drDetails(0)("recEnable") <> Val(arrDetails(6)) Then
                        drDetails(0)("ItemMeasurementDescr") = Trim(arrDetails(1))
                        drDetails(0)("SampleSizeID") = Trim(arrDetails(2))
                        drDetails(0)("SampleSizeValue") = Val(arrDetails(3))
                        drDetails(0)("Finding") = Trim(arrDetails(4))
                        drDetails(0)("InspectionResultID") = Trim(arrDetails(5))
                        drDetails(0)("recEnable") = Val(arrDetails(6))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_ItemMeasurement(ByRef strQryUpdate As String) As Boolean
            If Not blnItemMeasurement Then Return True
            Dim strNewID As String
            ' ------- Save Item Measurements -------------------------------------
            For intLoop = 0 To dtItemMeasurement.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtItemMeasurement.Rows(intLoop).Item("recDirty")) > 0 AndAlso Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")) <> "" Then
                    If Trim(dtItemMeasurement.Rows(intLoop).Item("pRowID")) = "" Then
                        If Val(dtItemMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_ItemMeasurement")
                            strQry = " INSERT INTO QRPOItemDtl_ItemMeasurement (pRowID, LocID, QRHdrID, QRPOItemDtlID, ItemID, ColorID, " & _
                                "       ItemMeasurementDescr, SampleSizeID, SampleSizeValue, Finding, InspectionResultID, recEnable, recAddDt, recDt, recUser)  " & _
                                " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRID & "', " & _
                                " " & IIf(Trim(strQRPOItemDtlID) = "", "NULL", "'" & strQRPOItemDtlID & "'") & ",  " & _
                                " " & IIf(Trim(strItemID) = "", "NULL", "'" & strItemID & "'") & ",  " & _
                                " " & IIf(Trim(strColorID) = "", "NULL", "'" & strColorID & "'") & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")), "'", "''") & "'") & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                " " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeValue")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeValue"))) & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")), "'", "''") & "'") & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                " 1, getDate(), getdate(),'" & CommonFxn.User.ID & "')"
                        End If
                    Else
                        strNewID = Trim(dtItemMeasurement.Rows(intLoop).Item("pRowID"))
                        If Val(dtItemMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strQry = " UPDATE QRPOItemDtl_ItemMeasurement SET " & _
                                "   ItemMeasurementDescr = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")), "'", "''") & "'") & ",  " & _
                                "   SampleSizeID = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                "   SampleSizeValue = " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeValue")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeValue"))) & ",  " & _
                                "   Finding = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")), "'", "''") & "'") & ",  " & _
                                "   InspectionResultID = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                                " WHERE pRowID = '" & strNewID & "' "
                        Else
                            strQry = " DELETE QRPOItemDtl_ItemMeasurement WHERE pRowID = '" & strNewID & "' "
                        End If
                    End If
                    If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Digital Images "
        Public Sub DisplayQRItemDetails_DigitalImage()
            If Not blnDigital Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Digitals")
            ' intItemsPerRow = 4 : intImageWidth = 60
            Dim iRow, iCol, iNoOfRow, iNoOfCol As Integer
            Dim strDefaultImageRowID As String

            ' ----- Identify Defualt Image Row ID -----------------------------
            strDefaultImageRowID = Trim(dtQRItemDtl.Rows(0).Item("DefaultImageRowID"))
            If Trim(strDefaultImageRowID) = "" AndAlso Not IsNothing(dtDigitalImage) AndAlso dtDigitalImage.Rows.Count > 0 Then strDefaultImageRowID = Trim(dtDigitalImage.Rows(0).Item("pRowID"))
            ' -----------------------------------------------------------------

            ' ================= Table Caption =======================================================
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_Digitals" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_Digitals' id='exImgQRItemDetails_Digitals' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='7' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_Digitals' name='anctblQRItemDetails_Digitals' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_Digitals" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Digitals")
            Response.Write("<input type='hidden' id='hdDigitalImage_Default' name='hdDigitalImage_Default' value='" & strDefaultImageRowID & "' />")
            If Not IsNothing(dtDigitalImage) Then If dtDigitalImage.Rows.Count > 0 Then Response.Write(" [" & Format(dtDigitalImage.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_Digitals" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= List of Images ======================================================
            Response.Write("<tr name='exQRItemDetails_Digitals' id='exQRItemDetails_Digitals' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' align='center' class='BorderLeftSilver BorderRightSilver questext2'>")

            iNoOfCol = 4 : intLoop = 0 : iNoOfRow = 0
            If Not IsNothing(dtDigitalImage) Then iNoOfRow = dtDigitalImage.Rows.Count / iNoOfCol
            If iNoOfRow = 0 OrElse (iNoOfRow * iNoOfCol) < dtDigitalImage.Rows.Count Then iNoOfRow += 1
            Response.Write("<table width='100%' cellspacing='0' cellpadding='0' width='100%' border='0' borderColor='silver'>")
            While iRow < iNoOfRow
                iCol = 0 : Response.Write("<tr height='120px'>")
                Do While iCol < iNoOfCol
                    Response.Write("<td nowrap align='center' valign='top' class='BorderRightSilver BorderTopSilver'>")
                    If Not IsNothing(dtDigitalImage) AndAlso intLoop < dtDigitalImage.Rows.Count Then
                        ' ----- Put Image -------------------------------------------------
                        Response.Write("<table width='100%' border='0' cellpadding='2' cellspacing='0'>")
                        Response.Write("<tr>")
                        Response.Write("    <td nowrap width='1%' align='right' valign='middle' class=''>")
                        Response.Write("        <input type=radio id='rbDigitalImage_Default' name='rbDigitalImage_Default' value='" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' " _
                            & " onclick=" & Chr(34) & "javascript:SetRadioLabel(this, GetValueObj('hdDigitalImage_Default'))" & Chr(34) & " " _
                            & " " & IIf((Trim(strDefaultImageRowID) = "" And intLoop < 1) Or Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) = Trim(strDefaultImageRowID), " checked ", "") & " " _
                            & " />")
                        Response.Write("    </td>")
                        Response.Write("    <td nowrap  align='center' valign='middle' class=''>")
                        Response.Write("        <input type='text' id='txtDigitalImage_ImgTitle' name='txtDigitalImage_ImgTitle' value ='" & Replace(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle")), "'", "''") & "' class='InputBorder questext2 Bold' style='width:100%;;text-align:center' />")
                        Response.Write("        <input type='hidden' id='hdDigitalImage_ImgName' name='hdDigitalImage_ImgName' value ='" & dtDigitalImage.Rows(intLoop).Item("ImgName") & "' /> ")
                        Response.Write("        <input type='hidden' id='hdDigitalImage_RowID' name='hdDigitalImage_RowID' value ='" & dtDigitalImage.Rows(intLoop).Item("pRowID") & "' /> ")
                        Response.Write("    </td>")
                        Response.Write("    <td nowrap width='1%' align='left' valign='middle' class=''>")
                        Response.Write("        <input type='checkbox' id='chkDigitalImage_RecEnable' name='chkDigitalImage_RecEnable' " & IIf(Val(dtDigitalImage.Rows(intLoop).Item("recEnable")) > 0, " checked ", "") & " />")
                        Response.Write("    </td>")
                        Response.Write("</tr>")
                        Response.Write("<tr>")
                        Response.Write("    <td align='center' valign='top' class='BorderTop' colspan = '3'>")
                        Response.Write("        <img id='ImgDigitalImage_ImgName' name='ImgDigitalImage_ImgName' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/blank.gif' alt='' style='margin-top: 2px; cursor: pointer'/>")
                        Response.Write("    </td>")
                        Response.Write("</tr>")
                        Response.Write("</table>")
                        ' -----------------------------------------------------------------
                    Else : Response.Write("&nbsp;")
                    End If

                    Response.Write("</td>")

                    intLoop += 1 : iCol += 1
                Loop
                Response.Write("</tr>") : iRow += 1
            End While
            Response.Write("</table>")

            Response.Write("</td></tr>")
            ' =======================================================================================

        End Sub

        Private Function BuildJScript_QRItemDetails_DigitalImages() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            Dim strImgValue As String
            strImgValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\##IMGNAME##"
            strImgValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                & "?ImageName=" & Replace(strImgValue, "\", "\\")
            strImgValue &= "&Width=180&Height=100"


            '----------------------Image Load ---------------------------------
            scScript.Append("DigitalImages_PreLoad();" & vbNewLine)
            scScript.Append("function DigitalImages_PreLoad() { " & vbNewLine)
            scScript.Append("   var i=0;" & vbNewLine)
            scScript.Append("   var oImg = GetValueObj('ImgDigitalImage_ImgName');" & vbNewLine)
            scScript.Append("   var oSrc = GetValueObj('hdDigitalImage_ImgName');" & vbNewLine)
            scScript.Append("   if (oImg == null) return; " & vbNewLine)
            scScript.Append("   DigitalImages_Load(i,oImg,oSrc);" & vbNewLine)
            scScript.Append("}" & vbNewLine)

            scScript.Append("function DigitalImages_Load(i,oImg,oSrc) { " & vbNewLine)
            scScript.Append("   var imgPath;" & vbNewLine)
            scScript.Append("    if(oSrc.length == undefined) {" & vbNewLine)
            scScript.Append("       imgPath = strTrans('" & strImgValue & "','##IMGNAME##',oSrc.value);" & vbNewLine)
            scScript.Append("       oImg.src = imgPath;" & vbNewLine)
            scScript.Append("       return;" & vbNewLine)
            scScript.Append("   }" & vbNewLine)
            scScript.Append("   if (i < oSrc.length) { " & vbNewLine)
            scScript.Append("       imgPath = strTrans('" & strImgValue & "','##IMGNAME##',oSrc[i].value); " & vbNewLine)
            scScript.Append("       oImg[i].src=imgPath; " & vbNewLine)
            scScript.Append("       i++; " & vbNewLine)
            scScript.Append("       setTimeout( function() {DigitalImages_Load(i,oImg,oSrc);},20); " & vbNewLine)
            scScript.Append("   } " & vbNewLine)
            scScript.Append("}  " & vbNewLine)
            '------------------------------------------------------------------

            '----------------------Upload A Image -----------------------------
            scScript.Append("function DigitalImages_SetFilePath() {   " & vbNewLine)
            scScript.Append("    var i, xFile, xst,ObjInputFile, ObjtxtTitle;  " & vbNewLine)
            scScript.Append("    ObjInputFile = GetValueObj('" & inpDigitalImages_UploadImage.ClientID & "'); " & vbNewLine)
            scScript.Append("    if(!IsBlank(ObjInputFile.value))  " & vbNewLine)
            scScript.Append("        {  " & vbNewLine)
            scScript.Append("        ClickServerSideButton('" & btnSubmit.ClientID & "');  " & vbNewLine)
            'scScript.Append("           xFile = ObjInputFile.value;  " & vbNewLine)
            'scScript.Append("           xst = xFile.split('\\');  " & vbNewLine)
            'scScript.Append("           xFile = xst[xst.length-1];  " & vbNewLine)
            'scScript.Append("           xst = xFile.split('.');  " & vbNewLine)
            'scScript.Append("           for(i=0, xFile='';i<xst.length-1;i++) xFile += ( IsBlank(xFile) ? '' : '.') + xst[i];  " & vbNewLine)
            'scScript.Append("           ObjtxtTitle.value = xFile;  " & vbNewLine)
            scScript.Append("	    }  " & vbNewLine)
            scScript.Append("}" & vbNewLine)

            '------------------------------------------------------------------

            ' ------- Get Object Values to Save -------------------------------
            scScript.Append("function jsOnSave_DigitalImages() { " & vbNewLine)
            scScript.Append("   var i, sSaveStr='', oHdRowID, oTxtDescr, oChkEnable; " & vbNewLine)
            scScript.Append("   oHdRowID = GetValueObj('hdDigitalImage_RowID'); " & vbNewLine)
            scScript.Append("   oTxtDescr = GetValueObj('txtDigitalImage_ImgTitle'); " & vbNewLine)
            scScript.Append("   oChkEnable = GetValueObj('chkDigitalImage_RecEnable'); " & vbNewLine)

            scScript.Append("   SetValue('hdSaveDigitalImage',''); " & vbNewLine)
            scScript.Append("   if(oHdRowID == null) return true;" & vbNewLine)

            scScript.Append("  if(oHdRowID.length == null) {" & vbNewLine)
            scScript.Append("               sSaveStr = oHdRowID.value +'|'+ oTxtDescr.value" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkEnable.checked) ? '1' : '0');" & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("       else {" & vbNewLine)
            scScript.Append("           for(i=0; i < oHdRowID.length; i++) {" & vbNewLine)
            scScript.Append("               sSaveStr += ((sSaveStr=='') ? '' : '~') " & vbNewLine)
            scScript.Append("                   + oHdRowID[i].value +'|'+ oTxtDescr[i].value" & vbNewLine)
            scScript.Append("                   +'|'+ ((oChkEnable[i].checked) ? '1' : '0');" & vbNewLine)
            scScript.Append("               } // for " & vbNewLine)
            scScript.Append("           }" & vbNewLine)
            scScript.Append("   SetValue('hdSaveDigitalImage',sSaveStr); " & vbNewLine)
            scScript.Append("   return true; 	 " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------

            Return scScript
        End Function

        Private Sub GetQRItemDetails_DigitalImage()
            If Not blnDigital Then Return
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "DefaultImageRowID", Trim(Request("hdDigitalImage_Default")), False)
            ' -----------------------------------------------------------------

            Dim drDetails() As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Measurement Chart -----------------------------------
            arrRowDetail = Split(Request("hdSaveDigitalImage"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 3 Then ReDim Preserve arrDetails(2)
                drDetails = dtDigitalImage.Select("pRowID = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length > 0 Then
                    If Trim(drDetails(0).Item("ImgTitle")) <> Trim(arrDetails(1)) _
                            Or Val(drDetails(0).Item("recEnable")) <> Val(arrDetails(2)) Then
                        drDetails(0)("ImgTitle") = Trim(arrDetails(1))
                        drDetails(0)("recEnable") = Val(arrDetails(2))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_UploadDigitalImage() As Boolean
            If Not blnDigital Then Return True
            If IsNothing(inpDigitalImages_UploadImage.PostedFile.FileName) OrElse Trim(inpDigitalImages_UploadImage.PostedFile.FileName) = "" Then Return True
            Dim strNewID, strFile, strFileName, strFileExtn, xtr() As String

            ' -- Get File Details ------------------------------------------------
            strFile = inpDigitalImages_UploadImage.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))
            xtr = Split(strFileName, ".")
            strFileName = Trim(xtr(0))
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' --------------------------------------------------------------------

            ' -- Insert Digital Record -------------------------------------------
            strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_Image") : strFile = Trim(strNewID) & "." & Trim(strFileExtn)
            strQry = "INSERT INTO QRPOItemDtl_Image (pRowID, LocID, QRHdrID, QRPOItemDtlID, ItemID, ColorID, Title, ImageName, ImageExtn, recEnable, recAddDt, recDt, recUser) " & _
                    "   VALUES ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRID & "', " & _
                    "       " & IIf(Trim(strQRPOItemDtlID) = "", "NULL", "'" & strQRPOItemDtlID & "'") & ",  " & _
                    "       " & IIf(Trim(strItemID) = "", "NULL", "'" & strItemID & "'") & ",  " & _
                    "       " & IIf(Trim(strColorID) = "", "NULL", "'" & strColorID & "'") & ", " & _
                    "       '" & Replace(Trim(strFileName), "'", "''") & "', '" & Replace(Trim(strFile), "'", "''") & "', " & _
                    "       '" & Replace(Trim(strFileExtn), "'", "''") & "', " & _
                    "       1, getDate(),getdate(),'" & CommonFxn.User.ID & "' )"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then ErrorCode2Msg("Could not upload image.") : Return False
            ' --------------------------------------------------------------------

            ' -- Upload Image ----------------------------------------------------
            Try
                strFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\" & strFile
                inpDigitalImages_UploadImage.PostedFile.SaveAs(strFileName)
            Catch ex As Exception
                ErrorCode2Msg(ex.Message)
                Return False
            End Try
            ' --------------------------------------------------------------------
            Return True
        End Function

        Private Function SaveQRItemDetails_DigitalImage(ByRef strQryUpdate As String, ByVal strQRPOItemDtlRowID As String) As Boolean
            If Not blnDigital Then Return True
            Dim drRow As DataRow()
            ' ------- Query to Save Header Details ----------------------------
            drRow = dtDigitalImage.Select("recDirty > 0 And recEnable < 1 And pRowID = '" & Trim(dtQRItemDtl.Rows(0).Item("DefaultImageRowID")) & "' ")
            If drRow.Length < 1 Then
                strQryUpdate &= " DefaultImageRowID = " & IIf(Trim(dtQRItemDtl.Rows(0).Item("DefaultImageRowID")) = "", "NULL", "'" & Trim(dtQRItemDtl.Rows(0).Item("DefaultImageRowID")) & "'") & ", "
            End If
            ' -----------------------------------------------------------------

            ' ------- Save On-site Test Description ---------------------------
            For intLoop = 0 To dtDigitalImage.Rows.Count - 1
                strQry = ""
                If Val(dtDigitalImage.Rows(intLoop).Item("recDirty")) > 0 And Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) <> "" Then
                    If Val(dtDigitalImage.Rows(intLoop).Item("recEnable")) > 0 Then
                        strQry = " UPDATE QRPOItemDtl_Image SET " & _
                            "   Title = " & IIf(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle")) = "", "NULL", "'" & Replace(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle")), "'", "''") & "'") & ",  " & _
                            "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' "
                    Else
                        If (Trim(dtQRItemDtl.Rows(0).Item("DefaultImageRowID")) = Trim(dtDigitalImage.Rows(intLoop).Item("pRowID"))) Then
                            strQry = " UPDATE QRPOItemDtl0 SET DefaultImageRowID = NULL " & _
                            " WHERE pRowID = '" & Trim(strQRPOItemDtlRowID) & "' "
                        End If
                        strQry &= " DELETE QRPOItemDtl_Image " & _
                                 " WHERE pRowID = '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' "
                    End If
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Enclosure"
        Public Sub DisplayQRItemDetails_Enclosure()
            If Not blnEnclosure Then Return
            Dim strValue, strValue1, strEnclDtlAnchor As String
            Dim blnHaveRows As Boolean
            blnHaveRows = False
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Enclosure")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_Enclosure' id='exHdrQRItemDetails_Enclosure' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='600px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_Enclosure" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_Enclosure' id='exImgQRItemDetails_Enclosure' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='7' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_Enclosure' name='anctblQRItemDetails_Enclosure' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_Enclosure" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Enclosure</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_Enclosure" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Enclosure Tables ====================================================
            Response.Write("<tr id = 'exQRItemDetails_Enclosure' name = 'exQRItemDetails_Enclosure' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' ------------------ PO Enclosure -----------------------------------------------
            If (dtEnclPO IsNot Nothing AndAlso dtEnclPO.Rows.Count > 0) Then
                blnHaveRows = True
                Response.Write("<tr height='24' class='white'>")
                Response.Write("<td nowrap width='4%' align='left' valign='middle' class='BorderLeftSilver BorderRightWhite BorderTopSilver Bold questext2 Silver'>&nbsp;PO")
                strValue = dtQRItemHdr.Rows(0).Item("BuyerPONo") : If Trim(strValue) = "" Then strValue = dtQRItemHdr.Rows(0).Item("PONo")
                If (strValue <> "") Then strValue = " - " & strValue
                Response.Write(strValue & "&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderTopSilver BorderRightWhite questext2 Silver bold'>&nbsp;Type&nbsp;</td>")
                Response.Write("<td nowrap width='60%' align='center' valign='middle' class='BorderTopSilver BorderRightWhite questext2 Silver bold'>&nbsp;Title&nbsp;</td>")
                Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderTopSilver BorderRightSilver questext2 Silver bold'>&nbsp;View&nbsp;</td>")
                Response.Write("</tr>")
                For intLoop = 0 To dtEnclPO.Rows.Count - 1
                    Response.Write("<tr height='24' class='white'>")
                    'Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='4%' align='right' valign='middle' class='BorderLeftSilver BorderTop BorderRight questext2'>&nbsp;" & (intLoop + 1) & ".&nbsp;</td>")
                    strEnclDtlAnchor = "javascript:EnclDtlEdit(" & Chr(34) & dtEnclPO.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & dtEnclPO.Rows(intLoop).Item("EnclType") & Chr(34) & ", " & Chr(34) & "51" & Chr(34) & ", " & Chr(34) & dtEnclPO.Rows(intLoop).Item("ContextID") & Chr(34) & ")"

                    '-- File Type--------------------------------------
                    Response.Write("<td width='30%' nowrap valign=middle class='BorderTop BorderRight'>")
                    Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & Replace(dtEnclPO.Rows(intLoop).Item("EnclFileType"), "'", "&#39;") & " &nbsp;</a>")
                    Response.Write("</td>")
                    '------------------------------------------------------

                    '-- Title Column ---------------------------------------
                    Response.Write("<td width='60%' valign=middle class='BorderTop BorderRight'>")
                    Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & Replace(dtEnclPO.Rows(intLoop).Item("Title"), "'", "&#39;") & " &nbsp;</a>")
                    Response.Write("</td>")
                    '------------------------------------------------------

                    '-- View Column ---------------------------------------
                    Response.Write("<td width='6%' valign=middle nowrap align=center class='BorderTop BorderRightSilver'>")
                    If Trim(dtEnclPO.Rows(intLoop).Item("ImageName")) <> "" Then
                        If Trim(dtEnclPO.Rows(intLoop).Item("FileIcon")) <> "" Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtEnclPO.Rows(intLoop).Item("FileIcon"))
                        Else
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                        End If
                        'strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/Enclousers/" & Trim(dtEnclPO.Rows(intLoop).Item("ImageName"))
                        strValue1 = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(dtEnclPO.Rows(intLoop).Item("ImagePathID"))) & "Enclousers/" & Trim(dtEnclPO.Rows(intLoop).Item("ImageName"))
                        Response.Write("<IMG style='CURSOR: pointer' alt='View Attachment' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>")
                    End If
                    Response.Write("&nbsp;</td>")
                    '-------------------------------------------------
                    Response.Write("</tr>")
                Next
            End If
            ' -------------------------------------------------------------------------------

            ' ------------------ PO Item Enclosure ------------------------------------------
            If (dtEnclPOItem IsNot Nothing AndAlso dtEnclPOItem.Rows.Count > 0) Then
                blnHaveRows = True
                Response.Write("<tr height='24' class='white'>")
                Response.Write("<td nowrap width='4%' align='left' valign='middle' class='BorderLeftSilver BorderRightWhite BorderTopSilver Bold questext2 Silver'>&nbsp;Item")
                strValue = dtQRItemHdr.Rows(0).Item("CustomerItemRef") : If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(Trim(dtQRItemHdr.Rows(0).Item("ItemNo")), 2)
                If Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl")) <> "" Then strValue &= " - " & Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl"))
                If (strValue <> "") Then strValue = " - " & strValue
                Response.Write(strValue & "&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderTopSilver BorderRightWhite questext2 Silver bold'>&nbsp;Type&nbsp;</td>")
                Response.Write("<td nowrap width='60%' align='center' valign='middle' class='BorderTopSilver BorderRightWhite questext2 Silver bold'>&nbsp;Title&nbsp;</td>")
                Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderTopSilver BorderRightSilver questext2 Silver bold'>&nbsp;View&nbsp;</td>")
                Response.Write("</tr>")

                For intLoop = 0 To dtEnclPOItem.Rows.Count - 1
                    Response.Write("<tr height='24' class='white'>")
                    ' Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='4%' align='right' valign='middle' class='BorderLeftSilver BorderTop BorderRight questext2'>&nbsp;" & (intLoop + 1) & ".&nbsp;</td>")

                    strEnclDtlAnchor = "javascript:EnclDtlEdit(" & Chr(34) & dtEnclPOItem.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & dtEnclPOItem.Rows(intLoop).Item("EnclType") & Chr(34) & ", " & Chr(34) & "52" & Chr(34) & ", " & Chr(34) & dtEnclPOItem.Rows(intLoop).Item("ContextID") & Chr(34) & ")"

                    '-- File Type--------------------------------------
                    Response.Write("<td nowrap width='30%' valign=middle class='BorderTop BorderRight'>")
                    Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & Replace(dtEnclPOItem.Rows(intLoop).Item("EnclFileType"), "'", "&#39;") & " &nbsp;</a>")
                    Response.Write("</td>")
                    '------------------------------------------------------

                    '-- Title Column ---------------------------------------
                    Response.Write("<td width='60%' valign=middle class='BorderTop BorderRight'>")
                    Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & Replace(dtEnclPOItem.Rows(intLoop).Item("Title"), "'", "&#39;") & " &nbsp;</a>")
                    Response.Write("</td>")
                    '------------------------------------------------------

                    '-- View Column ---------------------------------------
                    Response.Write("<td width='6%' valign=middle align=center  nowrapclass='BorderTop BorderRightSilver'>")
                    If Trim(dtEnclPOItem.Rows(intLoop).Item("ImageName")) <> "" Then
                        If Trim(dtEnclPOItem.Rows(intLoop).Item("FileIcon")) <> "" Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtEnclPOItem.Rows(intLoop).Item("FileIcon"))
                        Else
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                        End If
                        'strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/Enclousers/" & Trim(dtEnclPOItem.Rows(intLoop).Item("ImageName"))
                        strValue1 = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(dtEnclPOItem.Rows(intLoop).Item("ImagePathID"))) & "Enclousers/" & Trim(dtEnclPOItem.Rows(intLoop).Item("ImageName"))
                        Response.Write("<IMG style='CURSOR: pointer' alt='View Attachment' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>")
                    End If
                    Response.Write("&nbsp;</td>")
                    '-------------------------------------------------
                    Response.Write("</tr>")
                Next
            End If
            ' -------------------------------------------------------------------------------

            ' ------------------ TnA Enclosure ----------------------------------------------
            If (dtEnclTnA IsNot Nothing AndAlso dtEnclTnA.Rows.Count > 0) Then
                blnHaveRows = True
                Response.Write("<tr height='24' class='white'>")
                Response.Write("<td nowrap width='4%' align='left' valign='middle' class='BorderLeftSilver BorderRightWhite BorderTopSilver Bold questext2 Silver'>&nbsp;TnA")
                Response.Write("</td>")

                Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderTopSilver BorderRightWhite questext2 Silver bold'>&nbsp;Activity&nbsp;</td>")
                Response.Write("<td nowrap width='60%' align='center' valign='middle' class='BorderTopSilver BorderRightWhite questext2 Silver bold'>&nbsp;Title&nbsp;</td>")
                Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderTopSilver BorderRightSilver questext2 Silver bold'>&nbsp;View&nbsp;</td>")
                Response.Write("</tr>")

                For intLoop = 0 To dtEnclTnA.Rows.Count - 1
                    Response.Write("<tr height='24' class='white'>")
                    'Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='4%' align='right' valign='middle' class='BorderLeftSilver BorderTop BorderRight questext2'>&nbsp;" & (intLoop + 1) & ".&nbsp;</td>")

                    strEnclDtlAnchor = "javascript:EnclDtlEdit(" & Chr(34) & dtEnclTnA.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & dtEnclTnA.Rows(intLoop).Item("EnclType") & Chr(34) & ", " & Chr(34) & "41" & Chr(34) & ", " & Chr(34) & dtEnclTnA.Rows(intLoop).Item("ContextID") & Chr(34) & ")"

                    '-- Activity --------------------------------------
                    Response.Write("<td width='30%' nowrap valign=middle class='BorderTop BorderRight'>")
                    Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & Replace(dtEnclTnA.Rows(intLoop).Item("ActivityDs"), "'", "&#39;") & " &nbsp;</a>")
                    Response.Write("</td>")
                    '------------------------------------------------------

                    '-- Title Column --------------------------------------
                    Response.Write("<td width='60%' valign=middle class='BorderTop BorderRight'>")
                    Response.Write("<a class='AncHomePage XXSmall' href='" & strEnclDtlAnchor & "'>" & Replace(dtEnclTnA.Rows(intLoop).Item("Title"), "'", "&#39;") & " &nbsp;</a>")
                    Response.Write("</td>")
                    '------------------------------------------------------

                    '-- View Column ---------------------------------------
                    Response.Write("<td nowrap width='6%' valign=middle align=center class='BorderTop BorderRightSilver' >")
                    If Trim(dtEnclTnA.Rows(intLoop).Item("ImageName")) <> "" Then
                        If Trim(dtEnclTnA.Rows(intLoop).Item("FileIcon")) <> "" Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtEnclTnA.Rows(intLoop).Item("FileIcon"))
                        Else
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                        End If
                        'strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/Enclousers/" & Trim(dtEnclTnA.Rows(intLoop).Item("ImageName"))
                        strValue1 = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(dtEnclTnA.Rows(intLoop).Item("ImagePathID"))) & "Enclousers/" & Trim(dtEnclTnA.Rows(intLoop).Item("ImageName"))
                        Response.Write("<IMG style='CURSOR: pointer' alt='View Attachment' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>")
                    End If
                    Response.Write("&nbsp;</td>")
                    '-------------------------------------------------
                    Response.Write("</tr>")
                Next
            End If
            If Not blnHaveRows Then
                Response.Write("<tr height='24' class='white'>")
                Response.Write("<td nowrap width='100%' align='left' valign='middle' class='BorderLeftSilver BorderRightSilver BorderTopSilver questext2'>&nbsp;----None-----&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------------------------
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Enclosure Table=======================================================

            Response.Write("<tr>")
            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_Enclosure() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            '---------------------- Enclosure ---------------------------------
            scScript.Append(" function EnclDtlEdit(strpRowid, iEnclType, strContextType, strContextID) {" & vbNewLine)
            scScript.Append("   var iMode = 1;" & vbNewLine)
            scScript.Append("   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Enclosures/EnclEntry.aspx?OptionID=" & strOptionID & "&ContextID='+strContextID+'&ContextType='+strContextType+'&EnclType='+iEnclType+'&Mode=" & intMode & "&pRowID='+strpRowid+'&IsMandatory=0&NumVal=','Enclouser_Details','toolbars=no, scrollbars=no, status, width=450, height=150'); " & vbNewLine)
            scScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------
            Return scScript

        End Function
#End Region

#Region " Test Report"
        Public Sub DisplayQRItemDetails_TestReport()
            If Not blnTestReport Then Return
            Dim intTestValid, intUnreadComment, intTotalComment, intEnclCount As Integer
            Dim strValidDate, strIcon, strAlt As String
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_TestReport")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_TestReport' id='exHdrQRItemDetails_TestReport' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='600px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_TestReport" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_TestReport' id='exImgQRItemDetails_TestReport' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='7' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_TestReport' name='anctblQRItemDetails_TestReport' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_TestReport" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Test Report")
            If Not IsNothing(dtTnADtl) Then If dtTnADtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtTnADtl.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "QRItemDetails_TestReport" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Test Report Table ===================================================
            Response.Write("<tr id = 'exQRItemDetails_TestReport' name = 'exQRItemDetails_TestReport' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            If dtTnADtl IsNot Nothing AndAlso dtTnADtl.Rows.Count > 0 Then
                Response.Write("<tr height='24' class='white'>")
                Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderLeftSilver BorderRightWhite BorderTopSilver Silver questext2'>&nbsp;SR.<br/>No.&nbsp;</td>")
                Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderRightWhite Silver BorderTopSilver questext2'>&nbsp;Activity&nbsp;</td>")
                Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRightWhite Silver BorderTopSilver questext2'>&nbsp;Validity&nbsp;</td>")
                Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRightWhite Silver BorderTopSilver questext2'>&nbsp;Status&nbsp;</td>")
                Response.Write("<td nowrap width='18%' align='center' valign='middle' class='BorderRightSilver Silver BorderTopSilver questext2'>&nbsp;</td>")
                Response.Write("</tr>")
                For intLoop = 0 To dtTnADtl.Rows.Count - 1
                    'If ("17".IndexOf(dtTnADtl.Rows(intLoop).Item("ActivityType")) >= 0) Then
                    strValidDate = CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intLoop).Item("TestValidUpto"))
                    intEnclCount = Val(dtTnADtl.Rows(intLoop).Item("EnclCount"))


                    ' -- Check Test Report Status -----------------------------------
                    If Not IsDBNull(dtTnADtl.Rows(intLoop).Item("ExtendedDt")) Then
                        intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(intLoop).Item("TestValidUpto"), dtTnADtl.Rows(intLoop).Item("ExtendedDt"))
                    ElseIf Not IsDBNull(dtTnADtl.Rows(intLoop).Item("DeliveryDt")) Then
                        intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(intLoop).Item("TestValidUpto"), dtTnADtl.Rows(intLoop).Item("DeliveryDt"))
                    ElseIf Not IsDBNull(dtTnADtl.Rows(intLoop).Item("ConfirmDelDt")) Then
                        intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(intLoop).Item("TestValidUpto"), dtTnADtl.Rows(intLoop).Item("ConfirmDelDt"))
                    ElseIf Not IsDBNull(dtTnADtl.Rows(intLoop).Item("EndDt")) Then
                        intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(intLoop).Item("TestValidUpto"), dtTnADtl.Rows(intLoop).Item("EndDt"))
                    Else : intTestValid = 0
                    End If
                    intTestValid = IIf(intTestValid > 0, -1, IIf(intTestValid < 0, 1, 0))
                    ' ---------------------------------------------------------------

                    ' -- Check Comment Count ----------------------------------------
                    If dtTnADtl.Rows(intLoop).Item("CommentCount") > 0 Then
                        intUnreadComment = POFxn.GetCommentStats("41", Trim(dtTnADtl.Rows(intLoop).Item("TnAID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
                    Else : intUnreadComment = 0
                    End If
                    intTotalComment = Format(Val(dtTnADtl.Rows(intLoop).Item("CommentCount")), "0")
                    ' ---------------------------------------------------------------

                    Response.Write("<tr height='24' class='white'>")
                    Response.Write("<td nowrap width='2%' align='right' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & (intLoop + 1) & "&nbsp;</td>")
                    Response.Write("<td nowrap width='40%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & Trim(dtTnADtl.Rows(intLoop).Item("ActivityDs")) & "</td>")
                    Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    Response.Write(" <a class='" & IIf((intTestValid < 0 AndAlso strValidDate <> ""), "ErrorMessage Bold", "AncHomePage") & "'  ")
                    Response.Write("    href='javascript:OpenTestReport(" & Chr(34) & Trim(dtTnADtl.Rows(intLoop).Item("TnAID")) & Chr(34) & ")'>" & IIf(strValidDate = "", "None", "Valid till:&nbsp;" & strValidDate) & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    Response.Write("<div nowrap>")

                    Response.Write("<img src='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(intLoop).Item("EstimatedDt"), DateTime.Now) < 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass)) & "' />&nbsp;")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intLoop).Item("EstimatedDt")) & "")
                    Response.Write("</div>")

                    Response.Write("</td>")
                    Response.Write("</td>")
                    Response.Write("</td>")

                    Response.Write("<td nowrap width='18%' align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")

                    ' Comment 
                    strIcon = FrontObject.GetIcon(IIf(intTotalComment < 1, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty, IIf(intUnreadComment > 0, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon)))
                    strAlt = IIf(intTotalComment < 1, "", IIf(intUnreadComment > 0, intUnreadComment & " of ", "") & intTotalComment & " ") & "Comments"
                    Response.Write("<img style='CURSOR: pointer; " & IIf(intMode < 1, "visibility:hidden;", "") & "' " & _
                                   " alt='" & strAlt & "' onclick=javascript:jsCallComments(" & Chr(34) & "41" & Chr(34) & "," & Chr(34) & Trim(dtTnADtl.Rows(intLoop).Item("TnAID")) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & intMode & Chr(34) & ");  src='" & strIcon & "' name='imgViewLog' id='imgViewLog' />")

                    ' Enclosures
                    strIcon = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/" & IIf(Val(intEnclCount < 1), "icon_saveallempty.gif", "icon_saveall.gif")
                    strAlt = intEnclCount & " Enclosures"
                    Response.Write("<img style='CURSOR: pointer; " & IIf(intMode < 1, "visibility:hidden;", "") & "' " & _
                                    " alt='" & strAlt & "' onclick=javascript:jsCallEnclosures(" & Chr(34) & "41" & Chr(34) & "," & Chr(34) & Trim(dtTnADtl.Rows(intLoop).Item("TnAID")) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & intMode & Chr(34) & "); src='" & strIcon & "' name='imgViewLog2' id='imgViewLog2' />")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    'End If
                Next
            Else
                Response.Write("<tr height='24' class='white'>")
                Response.Write("<td nowrap width='100%' align='left' valign='middle' class='BorderLeftSilver BorderRightSilver BorderTopSilver questext2'>&nbsp;----None-----&nbsp;</td>")
                Response.Write("</tr>")
            End If
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Test Report Table ===================================================

            Response.Write("<tr>")
            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_TestReport() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            '----------------------- Test Report ------------------------------
            scScript.Append(" function OpenTestReport(jTnARowID) { " & vbNewLine)
            scScript.Append("	window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/TestReport/TestReportList.aspx?OptionID=" & strOptionID & "&POTnARowID='+jTnARowID+'&POType=" & Val(dtHdr.Rows(0).Item("POType")) & "&OpenMode=0','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            scScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------
            Return scScript

        End Function
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim strQRPOItemDtlRowID, sUpdate_SQL As String

            ' -- Get Form Values into Datatable -----------------------------------
            GetQRItemDetails_QuantityDetails()
            GetQRItemDetails_PackagingAppearance()
            GetQRItemDetails_PackagingMeasurement()
            GetQRItemDetails_Barcodes()
            GetQRItemDetails_OnSiteTest()
            GetQRItemDetails_Workmanship()
            GetQRItemDetails_SamplePurpose()
            GetQRItemDetails_ItemMeasurement()
            GetQRItemDetails_DigitalImage()
            SaveQRItemDetails_UploadDigitalImage()
            ' ---------------------------------------------------------------------

            ' == Save Datatables to Database ================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' ------- Insert Record ---------------------------------------------------------
            strQRPOItemDtlRowID = Trim(dtQRItemDtl.Rows(0).Item("pRowID"))
            If dtQRItemDtl.Rows.Count > 0 Then strQRPOItemDtlRowID = Trim(dtQRItemDtl.Rows(0).Item("pRowID"))
            If Trim(strQRPOItemDtlRowID) = "" Then
                strQRPOItemDtlRowID = CommonFxn.GenerateNewID("QRPOItemDtl0")
                strQry = "INSERT INTO QRPOItemDtl0 (pRowID, LocId, QRHdrID, QRPOItemDtlID, ItemID, ColorID, recEnable, recAddDt, recDt, recUser) " & _
                        "   VALUES ('" & strQRPOItemDtlRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strQRID & "', " & _
                        "       " & IIf(Trim(strQRPOItemDtlID) = "", "NULL", "'" & strQRPOItemDtlID & "'") & ",  " & _
                        "       " & IIf(Trim(strItemID) = "", "NULL", "'" & strItemID & "'") & ",  " & _
                        "       " & IIf(Trim(strColorID) = "", "NULL", "'" & strColorID & "'") & ",  " & _
                        "       1, getDate(),getdate(),'" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Item Details!!")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------------

            sUpdate_SQL = ""
            ' ------- Save Packaging Appearance Details ------------------------------------
            If Not SaveQRItemDetails_QuantityDetails(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Packaging - Appearance & Labeling Details!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Packaging Appearance Details ------------------------------------
            If Not SaveQRItemDetails_PackagingAppearance(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Packaging - Appearance & Labeling Details!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Packaging Measurement Details ------------------------------------
            If Not SaveQRItemDetails_PackagingMeasurement(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Packaging Measurement, Weight, & Quantity Details!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Barcodes Details -------------------------------------------------
            If Not SaveQRItemDetails_Barcodes(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Barcodes Details!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save On-site Test Details ---------------------------------------------
            If Not SaveQRItemDetails_OnSiteTest(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save On-site Test Details!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save  Workmanship - Visual Inspection Details -------------------------
            If Not SaveQRItemDetails_Workmanship(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save  Workmanship - Visual Inspection Details!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Sample Purpose ---------------------------------------------------
            If Not SaveQRItemDetails_SamplePurpose(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Sample Purpose Details!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Item Measurement -------------------------------------------------
            If Not SaveQRItemDetails_ItemMeasurement(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Item Measurement!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Digital Images ---------------------------------------------------
            If Not SaveQRItemDetails_DigitalImage(sUpdate_SQL, strQRPOItemDtlRowID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Digital Images Description Details!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Details ----------------------------------------------------------
            strQry = "UPDATE QRPOItemDtl0 SET " & sUpdate_SQL & " " & _
                "       recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                "   WHERE pRowID = '" & Trim(strQRPOItemDtlRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not Update Item Details!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Details ----------------------------------------------------------
            If Val(dtQRItemHdr.Rows(0).Item("recDirty")) > 0 AndAlso (Trim(strQRPOItemDtlID) <> "" OrElse Trim(dtQRItemHdr.Rows(0).Item("QRPOItemID")) <> "") Then
                strQry = "UPDATE QRPOItemDtl SET FurtherInspectionReqd = " & Val(dtQRItemHdr.Rows(0).Item("FurtherInspectionReqd")) & ", " & _
                    "   AcceptedQty = " & Val(dtQRItemHdr.Rows(0).Item("AcceptedQty")) & ", " & _
                    "   AvailableQty = " & Val(dtQRItemHdr.Rows(0).Item("AvailableQty")) & ", " & _
                    "   CriticalDefectsAllowed = " & Val(dtQRItemHdr.Rows(0).Item("CriticalDefectsAllowed")) & ", " & _
                    "   MajorDefectsAllowed = " & Val(dtQRItemHdr.Rows(0).Item("MajorDefectsAllowed")) & ", " & _
                    "   MinorDefectsAllowed = " & Val(dtQRItemHdr.Rows(0).Item("MinorDefectsAllowed")) & ", " & _
                    "   CriticalDefect = " & Val(dtQRItemHdr.Rows(0).Item("CriticalDefect")) & ", " & _
                    "   MajorDefect = " & Val(dtQRItemHdr.Rows(0).Item("MajorDefect")) & ", " & _
                    "   MinorDefect = " & Val(dtQRItemHdr.Rows(0).Item("MinorDefect")) & " " & _
                    "   WHERE pRowID = '" & IIf(Trim(strQRPOItemDtlID) <> "", Trim(strQRPOItemDtlID), Trim(dtQRItemHdr.Rows(0).Item("QRPOItemID"))) & "' "
                CommonFxn.ExecuteQuery(strQry)
            End If
            ' -------------------------------------------------------------------------------
            ' ===============================================================================================

            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            blnRefresh = True
            LoadDataTables()
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Delete Inspection "
        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            If Not POFxn.RemoveQualityReportItem(strQRID, strQRPOItemDtlID, 1) Then
                ErrorCode2Msg("Could not delete Item Details")
                intCloseMe = 0
                Exit Sub
            End If
            ErrorCode2Msg()
            intCloseMe = 1
            blnRefresh = True
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register for AJAX v1 --------------------------------------
            sbScript.Append(" <script type='text/jscript' language='javascript' src='ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append(" <script type='text/jscript' language='javascript' src='ajax/BuyerEaseBH.QRPOItemDtlEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ----- Register HTC Classes --------------------------------------
            sbScript.Append(" <style type='text/css'>.MultiListBoxQRItemDetails0_OnSite { BEHAVIOR: url(HTC/QRItemDetails0_OnSite.htc) } </style>" & vbNewLine)
            sbScript.Append(" <style type='text/css'>.MultiListBoxSamplePurpose { BEHAVIOR: url(HTC/QRItemDetails_SamplePurpose.htc) } </style>" & vbNewLine)
            sbScript.Append(" <style type='text/css'>.MultiListBoxItemMeasurement { BEHAVIOR: url(HTC/QRItemDetails0_ItemMeasurement.htc) } </style>" & vbNewLine)
            sbScript.Append(" <style type='text/css'>.MultiListBoxWorkmanShipDefectPoint { BEHAVIOR: url(HTC/QRItemDetails0_WorkmanShipDefectPoints.htc) } </style>" & vbNewLine)
            ' -----------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            ' ----- Load Combo Arrays -----------------------------------------
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("530", "", "", "", "pGenRowID"), "InspectionResult"))
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("320", "MainDescr + (CASE WHEN numVal1 > 0 Then ' (' + lTrim(Str(numVal1,10)) + ')' Else '' End)"), "SampleSizeID"))
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("545"), "SamplePurpose"))
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetInspectionLevelDataTable(), "InspectionLevel"))
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetInspectionLevelDataTable("QL"), "QLHdr"))
            ' -----------------------------------------------------------------

            ' ------------------- Call Submit ---------------------------------
            sbScript.Append(" function callSubmit(jMsg){ " & vbNewLine)
            sbScript.Append("   var jMsg='';" & vbNewLine)
            sbScript.Append("   if(!jsOnSave_QuantityDetails_ValidateIfPOHasBalance()) return false;" & vbNewLine)
            If blnPackagingAppearance Then sbScript.Append("   if(!jsOnSave_PackagingAppearance_LabelDetails()) return false;" & vbNewLine)
            If blnOnSiteTest Then sbScript.Append("   if(!jsOnSave_OnsiteTest()) return false;" & vbNewLine)
            If blnWorkmanship Then sbScript.Append("   if(!jsOnSave_WorkmanshipDefectPoints()) return false;" & vbNewLine)
            If blnSamplePurpose Then sbScript.Append("   if(!jsOnSave_SamplePurpose()) return false;" & vbNewLine)
            If blnItemMeasurement Then sbScript.Append("   if(!jsOnSave_ItemMeasurement()) return false;" & vbNewLine)
            If blnDigital Then sbScript.Append("   if(!jsOnSave_DigitalImages()) return false;" & vbNewLine)
            sbScript.Append("   if(!IsBlank(jMsg)) return confirm(jMsg);" & vbNewLine)
            sbScript.Append("     else return true;" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            ' --------------------------- Change Sample Size Value ------------
            sbScript.Append(" function jsChangeSampleSize(sCboSampleSize, sTxtSampleSize, jIdx) { " & vbNewLine)
            sbScript.Append(" var objCboSampleSize, objTextSampleSize; " & vbNewLine)
            sbScript.Append(" objCboSampleSize = GetValueObj('cbo'+ sCboSampleSize); " & vbNewLine)
            sbScript.Append(" objTextSampleSize = GetValueObj('txt'+ sTxtSampleSize); " & vbNewLine)
            sbScript.Append(" if(objCboSampleSize == null) return; " & vbNewLine)
            sbScript.Append(" if(objCboSampleSize != null && objCboSampleSize.length != null && objCboSampleSize[jIdx] != null) objCboSampleSize = objCboSampleSize[jIdx];" & vbNewLine)
            sbScript.Append(" if(objTextSampleSize != null && objTextSampleSize.length != null && objTextSampleSize[jIdx] != null) objTextSampleSize = objTextSampleSize[jIdx];" & vbNewLine)

            sbScript.Append(" if(objTextSampleSize != null) { " & vbNewLine)
            sbScript.Append(" if (objCboSampleSize.options[objCboSampleSize.selectedIndex].text == 'Other') { " & vbNewLine)
            sbScript.Append("           objTextSampleSize.style.display = ''; " & vbNewLine)
            sbScript.Append("       } " & vbNewLine)
            sbScript.Append("       else { " & vbNewLine)
            sbScript.Append("           objTextSampleSize.style.display = 'none'; " & vbNewLine)
            sbScript.Append("       } " & vbNewLine)
            sbScript.Append("  } " & vbNewLine)
            sbScript.Append("  SetComboValueByStr('cbo'+sCboSampleSize,'hd'+sCboSampleSize,jIdx);" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ----------------------Page Load----------------------------------
            sbScript.Append(" function jsContentPageLoad() { " & vbNewLine)
            sbScript.Append("     InitJS('INSPITEMDETAILS', QRPOItemDtlEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)

            If blnRefresh Then sbScript.Append("   SetParentAttributeByID('btnRefreshFromChild','','click','');" & vbNewLine)
            If intCloseMe = 1 Then sbScript.Append("   CloseME(); " & vbNewLine)
            If Not Page.IsPostBack Then sbScript.Append("  jsSetWindowPosition(980, screen.availHeight - 20, true);" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            ' ----------------------------------------------------------------

            ' ----------------------------------------------------------------
            sbScript.Append(BuildJScript_QRItemDetails_QuantityDetails())
            If blnPackagingAppearance Then sbScript.Append(BuildJScript_QRItemDetails_PackagingAppearance())
            If blnPackagingMeasurement Then sbScript.Append(BuildJScript_QRItemDetails_PackagingMeasurement())
            If blnBarcodes Then sbScript.Append(BuildJScript_QRItemDetails_Barcodes())
            If blnOnSiteTest Then sbScript.Append(BuildJScript_QRItemDetails_OnSiteTest())
            If blnWorkmanship Then sbScript.Append(BuildJScript_QRItemDetails_Workmanship())
            If blnSamplePurpose Then sbScript.Append(BuildJScript_QRItemDetails_SamplePurpose())
            If blnItemMeasurement Then sbScript.Append(BuildJScript_QRItemDetails_ItemMeasurement())
            If blnEnclosure Then sbScript.Append(BuildJScript_QRItemDetails_Enclosure())
            If blnTestReport Then sbScript.Append(BuildJScript_QRItemDetails_TestReport())
            If blnDigital Then sbScript.Append(BuildJScript_QRItemDetails_DigitalImages())
            ' ----------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace


