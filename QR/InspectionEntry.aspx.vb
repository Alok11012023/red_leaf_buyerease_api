Namespace BuyerEaseBH

    Partial Class InspectionEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public dtHdr, dtItemHdr, dtQRComment, dtSize, dtShipTo, dtShipToSize, dtShipToList, dtFormConfig As DataTable

        Public strOptionID, strpRowID, strQry, strAuditLog, strQRStatus, strBtnCaption, strPOTypeID, strPOItemNO As String
        Public intDtFormat, intMode, intInspectionMode, intCloseMe, intLoop, intOpenWindow, int2InspectCartons, iRule_POTnATargetDate, intVendorAcceptance As Integer
        Public blnRefresh, blnSendEmail As Boolean
        Public blnShowAllPorts, blnShowSizeQty, blnShowShipToQty, blnUserSelection, blnShowInspectedQty, blnShowCartons, blnShowDefects, IsPOApprovalEnabled, blnModifyInspectionDt As Boolean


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
            Ajax.Utility.RegisterTypeForAjax(GetType(InspectionEntry))
            blnShowAllPorts = True
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intOpenWindow = Val(Request("OpenAdd"))

            If Trim(Request("hdRowID")) <> "" Then strpRowID = Trim(Request("hdRowID"))
            If Val(Request("hdOpenWindow")) > 0 Then intOpenWindow = Val(Request("hdOpenWindow"))

            If Not Page.IsPostBack Then
                strQry = ""
                If Val(FrontObject.RetrieveInfo("QRFeedbackhdr", "pRowID = '" & Trim(strpRowID) & "'", "ISNULL(InspectionVersion,0)")) > 0 Then
                    strQry = "InspectionReportEntry.aspx"
                Else
                    If Trim(strpRowID) <> "" Then
                        intLoop = Val(FrontObject.RetrieveInfo("QRFeedbackhdr", "pRowID = '" & Trim(strpRowID) & "'", "ISNULL(InspectionMode,0)"))
                    Else : intLoop = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionMode, FrontCommon.InspectionActivityGroup.Final)
                    End If
                    strQry = IIf(intLoop = 1, "InspectionEntryX.aspx", IIf(intLoop > 1, "InspectionReportEntry.aspx", ""))
                End If
                If Trim(strQry) <> "" Then Response.Redirect(Request.RawUrl.Replace("InspectionEntry.aspx", strQry))
            End If

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            iRule_POTnATargetDate = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~53"))

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            ' ----- Load Documents Menu ----------------------------------------
            ' BuildDocMenu()
            ' ------------------------------------------------------------------

            cboInspectionLvl.Attributes.Add("onChange", "GetSampleSizeQty()")
            cboQLMajor.Attributes.Add("onChange", "GetSampleSizeQty()")
            cboQLMinor.Attributes.Add("onChange", "GetSampleSizeQty()")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the Inspection No. " & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & "')")

            Me.Title = "Inspection Report (No. " & IIf(Trim(strpRowID) = "", "NEW", FrontObject.removeZeros(strpRowID, 3))
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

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
            Dim drow As DataRow

            ' ======== Load Query ==========================================================================
            ' -------- Load Header ---------------------------------------------
            strQry = " Select QRHdr.pRowID, QRHdr.POType, QRHdr.DefectListType, QRHdr.InspectionDt, QRHdr.RecApproveDt, QRHdr.RecApproveUser, " & _
                " QRHdr.AQLFormula, QRHdr.AutoFillQty, QRHdr.AutoFillAcceptedQty, QRHdr.AutoFillCarton, " & _
                " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(QRHdr.CompanyID,'') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, QRHdr.VendorContact, " & _
                " ISNULL(QRHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR, " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " ISNULL(QRHdr.SampleCodeID, '') as SampleCodeID, ISNULL(SampleSize.MainDescr,'') as SampleSizeDescr, " & _
                " ISNULL(QRHdr.InspectionLevel, '') as InspectionLevelID, " & _
                " ISNULL(QRHdr.QLMajor,'') as QLMajorID, ISNULL(QRHdr.QLMinor, '') as QLMinorID, " & _
                " QRHdr.AvailableQty, QRHdr.AllowedInspectionQty, QRHdr.InspectedQty, QRHdr.AcceptedQty, " & _
                " QRHdr.CartonsPacked, QRHdr.AllowedCartonInspection, QRHdr.CartonsInspected, " & _
                " QRHdr.CritialDefectsAllowed, QRHdr.MajorDefectsAllowed, QRHdr.MinorDefectsAllowed, " & _
                " QRHdr.CriticalDefect, QRHdr.MajorDefect,  QRHdr.MinorDefect," & _
                " ISNULL(QRHdr.Status, '') as Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr, "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " (Case ISNULL(QRHdr.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            Else
                strQry &= " ISNULL((" & POFxn.GetQRTeamMode("QRHdr", CommonFxn.User.ID) & "),'-1') As TeamMode, "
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
                " QRHdr.VendorAcceptanceOn, ISNULL(QRHdr.VendorAcceptanceComment,'') As VendorAcceptanceComment, " & _
                " ISNULL(QRHdr.VendorAcceptanceHostAddress,'') As VendorAcceptanceHostAddress, " & _
                " QRHdr.VendorAcceptanceIntimation, ISNULL(QRHdr.InspectionMode,0) As InspectionMode " & _
                " " & _
                " From QRFeedbackhdr QRHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Left Join AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId  " & _
                " Left Join GenMst SampleSize On SampleSize.pGenRowID = QRHdr.SampleCodeID  " & _
                " Left Join GenMst gdPOQAStatus On gdPOQAStatus.pGenRowID = QRHdr.POQAStatusID " & _
                " Left Join GenMst gdPOQAChange On gdPOQAChange.pGenRowID = QRHdr.POQAStatusChangeID " & _
                " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " Left Join UserMaster um On um.pUserID = QRHdr.recUser " & _
                " Left Join UserMaster Addum On Addum.pUserID = QRHdr.recAddUser " & _
                " Where QRHdr.pRowID = '" & strpRowID & "'"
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

            ' -- Load Inspection Report PO Item Details ------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrId, ISNULL(POTnA.pRowID,'') As POTnARowID, /*QRItem.POTnARowID, */ " & _
                " ISNULL(QRItem.SampleCodeID, '') as SampleCodeID, ISNULL(SampleSize.MainDescr,'') as SampleSizeDescr, " & _
                " QRItem.AvailableQty, QRItem.AllowedInspectionQty, QRItem.InspectedQty, QRItem.AcceptedQty, QRItem.FurtherInspectionReqd, " & _
                " QRItem.CartonsPacked, QRItem.AllowedCartonInspection, QRItem.CartonsInspected, " & _
                " QRItem.CriticalDefectsAllowed, QRItem.MajorDefectsAllowed, QRItem.MinorDefectsAllowed, " & _
                " QRItem.CriticalDefect, QRItem.MajorDefect, QRItem.MinorDefect, " & _
                " ISNULL(gdResult_PKG_App.MainDescr,'') As PKG_App_InspectionResult, " & _
                " ISNULL(gdResult_PKG_Me.MainDescr,'') As PKG_Me_InspectionResult, " & _
                " ISNULL(gdResult_Barcode.MainDescr,'') As Barcode_InspectionResult, " & _
                " ISNULL(gdResult_OnSiteTest.MainDescr,'') As OnSiteTest_InspectionResult, " & _
                " ISNULL(gdResult_WorkmanShip.MainDescr,'') As WorkmanShip_InspectionResult, " & _
                " ISNULL(gdResult_Overall.MainDescr,'') As Overall_InspectionResult, " & _
                " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.pRowID,'') As POID, PO.POType, " & _
                " PO.OrderType, ISNULL(genPOLvl.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr, " & _
                " ISNULL(PO.MRTeam,'') As MRTeam, ISNULL(shMR.UserName,'') As MRName, " & _
                " PO.ReciptDate, PO.BuyerPODt, Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As ShipTargetDt, " & _
                " Hdr.ExFactory, Hdr.ExtendedDt, Hdr.HotStatus, " & _
                " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   Where DlyExtn.POItemHdrID = Hdr.pRowID),0) As NoOfExtension, " & _
                " ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)) As LatestDelDt, " & _
                " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt))) As ETD, POTnA.EstimatedDt, " & _
                " ISNULL(Hdr.pRowID,'') as POHdrRowID, ISNULL(Hdr.SizeGroupID,'') as POSizeGroupID, " & _
                " ISNULL(Hdr.ItemID,'') as SetItemID, ISNULL(DtlItm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, " & _
                " ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                " ISNULL(Dtl.pRowID,'') as PODtlRowID, ISNULL(Dtl.ItemID,'') as ItemID, Dtl.OrderQty, " & _
                " ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(Dtl.ColorID,'') As ColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(Hdr.SizeGroupID, ISNULL(DtlItm.SizeGroupID,'')) As ItemSizeGroupID /*ISNULL(DtlItm.SizeGroupID,'')*/, " & _
                " ISNULL((Select Top 1 gdSz.SizeGroupDescr From POItemDtlSizeDtl poSz " & _
                "           Inner Join GenSizeGroupMst gdSz on gdSz.pRowID = poSz.ItemSizeID " & _
                "           Where poSz.POItemDtlID = Dtl.pRowID And poSz.SetSizeID is null),'') As SizeDescr, " & _
                " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(gdProduct.MainDescr,'') As Product, Dtl.EndDt, " & _
                " ISNULL((Select Count(*) From POTnA a Where a.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                "       And a.ActualDt is null And a.EstimatedDt is not null " & _
                "       And DateDiff(dd, a.EstimatedDt, POTnA.EstimatedDt) > 0 " & _
                "       And a.SubTeamID = POTnA.SubTeamID),0) As TnANotDoneCount, " & _
                " ISNULL((Select Count(*) From QRPOItemDtl AnyQRItem " & _
                "       Inner Join QRFeedbackhdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItem.QRHdrID " & _
                "                   And AnyQRHdr.ActivityID = QRHdr.ActivityID " & _
                "       Where AnyQRItem.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                "       And AnyQRItem.QRHdrID <> QRItem.QRHdrID),0) as OtherQualityReportCount, " & _
                " ISNULL((Select SUM(Case " & _
                "                   When QRH.Status in ('00','10') Then QRPO.OrderQty " & _
                "                   When QRH.Status in ('40','45','50') Then QRP.AcceptedQty " & _
                "                   Else QRP.AvailableQty " & _
                "               End) As EarlierInspected " & _
                "       From QRPOItemDtl QRP " & _
                "       Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID And QRH.ActivityID = QRHdr.ActivityID " & _
                "                   And QRH.Status in ('00','10','30','40','45','50') " & _
                "       Inner Join POItemDtl QRPO on QRPO.pRowID = QRP.POItemDtlRowID " & _
                "       Where QRP.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                "           And QRP.QRHdrID <> QRItem.QRHdrID),0) as EarlierInspected, " & _
                " QRItem.SampleRqstHdrlRowID, ISNULL(SmplRqstHdr.OPQty,0) as MstPackQty, " & _
                " (Select Count(*) From POItemHdrShipToDtl Where POItemHdrShipToDtl.POItemHdrID =  Hdr.pRowID) As ShipToCount, " & _
                " 0 As recDirty, 0 As RemoveFlag, 0 As SizeBreakUP, 0 As ShipToBreakUP, " & _
                " POItemStatus = dbo.fnPOItemStatus(PO.Status, Hdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " PO.status as POStatus, Hdr.Status as ItemStatus, " & _
                " ISNULL(DtlItm.BaseMatID,'') As BaseMatID, ISNULL(mm.ItemDescr,'') As BaseMatDescr " & _
                " From QRPOItemDtl QRItem " & _
                " Inner Join QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
                " Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
                " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID  " & _
                " Inner Join POHdr PO on PO.pRowID = Hdr.POID  " & _
                " LEFT JOIN QRPOItemDtl0 dtl0 On dtl0.QRHdrID = QRItem.QRHdrID  " & _
                "           AND ((dtl0.QRPOItemDtlID = QRItem.pRowID) " & _
                "               Or (dtl0.ItemID = Dtl.ItemID AND ISNULL(dtl0.ColorID,'') = ISNULL(Dtl.ColorID,'')))  " & _
                " LEFT JOIN GenMst gdResult_Overall On gdResult_Overall.GenID = '530' AND gdResult_Overall.pGenRowID = dtl0.Overall_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_PKG_App On gdResult_PKG_App.GenID = '530' AND gdResult_PKG_App.pGenRowID = dtl0.PKG_App_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_PKG_Me On gdResult_PKG_Me.GenID = '530' AND gdResult_PKG_Me.pGenRowID = dtl0.PKG_Me_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_Barcode On gdResult_Barcode.GenID = '530' AND gdResult_Barcode.pGenRowID = dtl0.Barcode_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_OnSiteTest On gdResult_OnSiteTest.GenID = '530' AND gdResult_OnSiteTest.pGenRowID = dtl0.OnSiteTest_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_WorkmanShip On gdResult_WorkmanShip.GenID = '530' AND gdResult_WorkmanShip.pGenRowID = dtl0.WorkmanShip_InspectionResultID " & _
                " Left Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
                " Left Join vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                " Left join gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
                " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                " Left join GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                " Left Join GenMst SampleSize On SampleSize.pGenRowID = QRItem.SampleCodeID  " & _
                " Left join GenMst genPOLvl On genPOLvl.pGenRowID = PO.POLevelID " & _
                " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = PO.ProjectName " & _
                " Left Join GenMst GenPOCatg On GenPOCatg.pGenRowID = PO.POCatgID " & _
                " Left join SampleRqstHdr SmplRqstHdr On SmplRqstHdr.pRowID = QRItem.SampleRqstHdrlRowID " & _
                " Left join SubTeamHeader shMR ON shMR.pRowID = PO.MRTeam " & _
                " Where QRItem.QRHdrID = '" & strpRowID & "' " & _
                " Order By QRItem.pRowID "
            ' ------------------------------------------------------------------
            ' -- Load Inspection Report PO Item Size Break-up ------------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRSz.QRPOItemDtlID, QRSz.SizeID, QRSz.AvailableQty, QRSz.AcceptedQty " & _
                " From QRPOItemDtl QRItem " & _
                " Inner Join QRPOItemSizeDtl QRSz on QRSz.QRPOItemDtlID = QRItem.pRowID " & _
                " Where QRItem.QRHdrID = '" & strpRowID & "' "
            ' ------------------------------------------------------------------
            ' -- Load Inspection Report PO Item Ship To Break-up ---------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRShp.QRPOItemDtlID, QRShp.ShipToID, QRShp.AvailableQty, QRShp.AcceptedQty " & _
                " From QRPOItemDtl QRItem " & _
                " Inner Join QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRItem.pRowID " & _
                " Where QRItem.QRHdrID = '" & strpRowID & "' "
            ' ------------------------------------------------------------------
            ' -- Load Inspection Report PO Item Ship To & Size Break-up --------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRShpSz.QRPOItemDtlID, QRShpSz.ShipToID, QRShpSz.SizeID, QRShpSz.AvailableQty, QRShpSz.AcceptedQty " & _
                " From QRPOItemDtl QRItem " & _
                " Inner Join QRPOItemShipToSizeDtl QRShpSz on QRShpSz.QRPOItemDtlID = QRItem.pRowID " & _
                " Where QRItem.QRHdrID = '" & strpRowID & "' "
            ' ------------------------------------------------------------------
            ' -- Load Inspection Report Comments -------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select pRowID, Comments, 0 As RemoveFlag " & _
                " From QRFeedbackComments " & _
                " Where QRHdrID = '" & strpRowID & "' Order by pRowID "
            ' ------------------------------------------------------------------
            ' -- Initialize Ship To List ---------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select Convert(char(10),'') As ShipToID, Convert(varchar(100),'') As ShipToDs, " & _
                " 0 As ShipToSeq, 0 As IsSelected Where 1=2 "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            dtItemHdr = DataSet.Tables(1)
            dtSize = DataSet.Tables(2)
            dtShipTo = DataSet.Tables(3)
            dtShipToSize = DataSet.Tables(4)
            dtQRComment = DataSet.Tables(5)
            dtShipToList = DataSet.Tables(6)
            ' ==============================================================================================

            ' -------- Set Header in Add Mode ----------------------------------
            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drow = dtHdr.NewRow()
                drow.Item("pRowID") = ""
                drow.Item("POType") = ""
                drow.Item("DefectListType") = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.DefectListType, FrontCommon.InspectionActivityGroup.Final)
                drow.Item("InspectionDt") = Now()
                drow.Item("CustomerID") = ""
                drow.Item("Customer") = ""
                drow.Item("CompanyID") = ""
                drow.Item("CompanyName") = ""
                drow.Item("VendorID") = ""
                drow.Item("Vendor") = ""
                drow.Item("VendorAddressID") = ""
                drow.Item("VendorContact") = ""
                drow.Item("QRID") = ""
                drow.Item("QR") = ""
                drow.Item("InspectorID") = ""
                drow.Item("Inspector") = ""
                drow.Item("ActivityID") = ""
                drow.Item("Activity") = ""
                drow.Item("SampleCodeID") = ""
                drow.Item("SampleSizeDescr") = ""
                drow.Item("InspectionLevelID") = ""
                drow.Item("QLMajorId") = ""
                drow.Item("QLMinorId") = ""
                drow.Item("TypeofInspection") = ""
                drow.Item("InspectionPlan") = ""
                drow.Item("SamplingPlan") = ""

                drow.Item("InspectionMode") = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionMode, FrontCommon.InspectionActivityGroup.Final)
                drow.Item("AQLFormula") = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.AQLCalculations, FrontCommon.InspectionActivityGroup.Final)

                drow.Item("AutoFillQty") = 1
                drow.Item("AutoFillCarton") = 1
                drow.Item("AutoFillAcceptedQty") = 1

                drow.Item("AvailableQty") = 0
                drow.Item("AllowedInspectionQty") = 0
                drow.Item("InspectedQty") = 0
                drow.Item("AcceptedQty") = 0

                drow.Item("CartonsPacked") = 0
                drow.Item("AllowedCartonInspection") = 0
                drow.Item("CartonsInspected") = 0

                drow.Item("CritialDefectsAllowed") = Val(FrontObject.RetrieveInfo("CompanyMaster", "1=1", "Str(CriticalAllowed,5,0)"))
                drow.Item("MajorDefectsAllowed") = 0
                drow.Item("MinorDefectsAllowed") = 0

                drow.Item("CriticalDefect") = 0
                drow.Item("MajorDefect") = 0
                drow.Item("MinorDefect") = 0

                drow.Item("Status") = "00"
                drow.Item("StatusDescr") = ""
                drow.Item("TeamMode") = 0

                drow.Item("POStatusDirty") = 0
                drow.Item("POQAStatusID") = ""
                drow.Item("POQAStatusDs") = ""
                drow.Item("POQAStatusChangeID") = ""
                drow.Item("POQAStatusChangeDs") = ""
                drow.Item("POQAStatusChangeDescr") = ""
                drow.Item("POQAStatusReason") = ""

                ' -------- Load Defaults QR -----------------------
                strQry = " Select d.SubTeamHdrID From SubTeamDetail d, SubTeamHeader h " & _
                    " Where h.pRowID = d.SubTeamHdrID And h.UserType = '03' and d.UserID = '" & CommonFxn.User.ID & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    drow.Item("QRID") = DataSet.Tables(0).Rows(0).Item("SubTeamHdrID")
                End If
                '------------------------------------------------------------------------------
                ' -------------------------------------------------
                dtHdr.Rows.Add(drow)
            Else
                ' ----- Audit Log ---------------------------------
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                ' -------------------------------------------------
            End If
            ' ------------------------------------------------------------------

            ' ---- Set Variables -----------------------------------------------
            strQRStatus = Trim(dtHdr.Rows(0).Item("Status"))

            '' 0~Square root of To-Inspect-Qty|1~Square Root of Available-Cartons|3~Double of Square Root of Available-Cartons|2~(To-Inspect Qty) * (Cartons Packed) / (Available QTY)|9~Hide
            int2InspectCartons = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.NoOfToInspectCartonCalculation, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Not Required|1~Required
            intVendorAcceptance = 0 '' FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, Trim(dtHdr.Rows(0).Item("ActivityID")))

            If Trim(strpRowID) <> "" Then
                intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))
            Else : intInspectionMode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionMode, FrontCommon.InspectionActivityGroup.Final)
            End If

            blnUserSelection = intInspectionMode = 1 : blnShowInspectedQty = intInspectionMode < 1

            '' 0~Show|7~Hide
            blnShowCartons = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.CartonPackDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 5

            '' 0~Show & Always Print|1~Show, but print if specified|2~Show, Do not print|7~Hide
            blnShowDefects = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.WorkmanshipAndDefectChecklist, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 5

            blnShowSizeQty = True : blnShowShipToQty = True
            If FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))) <> FrontCommon.InspectionActivityGroup.Final Then
                '' 0~Not Applicable|1~Applicable
                blnShowSizeQty = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SizeWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
                blnShowShipToQty = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PortWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
            End If
            ' ------------------------------------------------------------------

            ' ---- Set Mode ----------------------------------------------------
            If intMode = 1 Then
                If CommonFxn.User.ContactType > 0 Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            Else
                If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
                If InStr("--20--40--45--50--60--62--65--", Trim(dtHdr.Rows(0).Item("Status"))) > 0 _
                        Or Val(dtHdr.Rows(0).Item("TeamMode")) > 0 Then       ' Accepted, Rejected
                    intMode = 0
                Else
                    intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
                End If
            End If
            '------------------------------------------------------------------

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtHdr.Rows(0).Item("POType")
            ' -----------------------------------------------------------------

            '----- Parse PO Type ----------------------------------------------
            If blnUserSelection Then
                strQry = " SELECT TOP 1 POItemHdr.POID, ISNULL(POHdr.IIPONo,'') As PONo, " & _
                   " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo, " & _
                   " CONVERT(int, POHdr.Status) As POStatus " & _
                   " FROM QRPOItemDtl QRDtl " & _
                   " INNER JOIN POItemDtl ON POItemDtl.pRowID = QRDtl.POItemDtlRowID  " & _
                   " INNER JOIN POItemHdr ON POItemHdr.pRowID = POItemDtl.POItemHdrID   " & _
                   " INNER JOIN POHDR ON POHdr.pRowID = POItemHdr.POID   " & _
                   " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID  " & _
                   " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                   " WHERE QRDtl.QRHdrID = '" & Trim(strpRowID) & "' " & _
                   " ORDER BY QRDtl.pRowID "
                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count > 0 Then
                    dtHdr.Rows(0).Item("POID") = Trim(DataSet.Tables(0).Rows(0).Item("POID"))
                    dtHdr.Rows(0).Item("PONo") = Trim(DataSet.Tables(0).Rows(0).Item("PONo"))
                    dtHdr.Rows(0).Item("BuyerPONo") = Trim(DataSet.Tables(0).Rows(0).Item("BuyerPONo"))
                    dtHdr.Rows(0).Item("POStatus") = Val(DataSet.Tables(0).Rows(0).Item("POStatus"))
                End If
            End If
            '------------------------------------------------------------------

            ' ----- Load & Set Combo -------------------------------------------
            If Not IsPostBack Then
                FrontObject.FillInspectionLevel(cboInspectionLvl)
                FrontObject.FillInspectionLevel(cboQLMajor, "QL")
                FrontObject.FillInspectionLevel(cboQLMinor, "QL")
                FrontObject.FillGenDef(cboActivity, "045", "", "LocID='SYS'")
                FrontObject.FillSubTeam(cboQRID, "'03'", "", "", IIf(Trim(strpRowID) = "", CommonFxn.User.ID, ""))
                FrontObject.FillSysData(cboStatus, "36")
                FrontObject.FillGenDef(cboPOQAStatus, "360", "", "", "[not selected]", "pGenRowID")
                FrontObject.FillGenDef(cboTypeInspection, "505", "", "", "", "pGenRowID")
                FrontObject.FillGenDef(cboInspectionPlan, "510", "", "", "[Not Selected]", "pGenRowID")
                FrontObject.FillGenDef(cboSamplePlan, "515", "", "", "[Not Selected]", "pGenRowID")

                FrontObject.FindDropDown(cboInspectionLvl, dtHdr.Rows(0).Item("InspectionLevelId"))
                FrontObject.FindDropDown(cboQLMajor, dtHdr.Rows(0).Item("QLMajorId"))
                FrontObject.FindDropDown(cboQLMinor, dtHdr.Rows(0).Item("QLMinorId"))
                FrontObject.FindDropDown(cboQRID, dtHdr.Rows(0).Item("QRID"))
                FrontObject.FindDropDown(cboStatus, dtHdr.Rows(0).Item("Status"))
                FrontObject.FindDropDown(cboActivity, dtHdr.Rows(0).Item("ActivityID"))
                FrontObject.FindDropDown(cboPOQAStatus, dtHdr.Rows(0).Item("POQAStatusID"))
                FrontObject.FindDropDown(cboTypeInspection, dtHdr.Rows(0).Item("TypeofInspection"))
                FrontObject.FindDropDown(cboInspectionPlan, dtHdr.Rows(0).Item("InspectionPlan"))
                FrontObject.FindDropDown(cboSamplePlan, dtHdr.Rows(0).Item("SamplingPlan"))
            End If

            If Trim(strpRowID) <> "" And (Not IsPostBack Or Trim(dtHdr.Rows(0).Item("InspectorID")) = "") Then
                If Trim(dtHdr.Rows(0).Item("QRID")) <> "" Then
                    FrontObject.FillEnableSubTeamMembers(cboInspectorId, Trim(dtHdr.Rows(0).Item("QRID")), , , Trim(dtHdr.Rows(0).Item("InspectorID")))
                End If
                If Trim(dtHdr.Rows(0).Item("VendorID")) <> "" Then
                    FrontObject.FillAssociateAddress(cboVendorAddress, "02", dtHdr.Rows(0).Item("VendorID"), "AddrType < 30", "[" & CommonFxn.SystemValues.Item("CompanyName") & "]")
                End If
            End If

            If Not IsPostBack Then
                FrontObject.FindDropDown(cboInspectorId, dtHdr.Rows(0).Item("InspectorID"))
                FrontObject.FindDropDown(cboVendorAddress, dtHdr.Rows(0).Item("VendorAddressID"))
            End If
            ' ------------------------------------------------------------------
            cboQRID.Enabled = intMode > 0 And cboQRID.Items.Count > 1 And Trim(strpRowID) = ""
            cboActivity.Enabled = intMode > 0 And cboActivity.Items.Count > 1 And Trim(strpRowID) = ""

            cboInspectionLvl.Enabled = intMode > 0 And cboInspectionLvl.Items.Count > 1
            cboQLMajor.Enabled = intMode > 0 And cboQLMajor.Items.Count > 1
            cboQLMinor.Enabled = intMode > 0 And cboQLMinor.Items.Count > 1

            cboTypeInspection.Enabled = intMode > 0 And cboTypeInspection.Items.Count > 1
            cboInspectionPlan.Enabled = intMode > 0 And cboInspectionPlan.Items.Count > 1
            cboSamplePlan.Enabled = intMode > 0 And cboSamplePlan.Items.Count > 1

            cboStatus.Enabled = intMode > 0 And cboStatus.Items.Count > 1 And Trim(strpRowID) <> ""
            cboPOQAStatus.Enabled = intMode > 0 And cboPOQAStatus.Items.Count > 1 And Trim(strpRowID) <> ""
            cboVendorAddress.Enabled = intMode > 0 And cboVendorAddress.Items.Count > 1 And Trim(strpRowID) <> ""
            cboInspectorId.Enabled = intMode > 0 And cboInspectorId.Items.Count > 1 And Trim(strpRowID) <> ""

            btnSubmit.Visible = intMode > 0
            btnRework.Visible = Trim(strpRowID) <> "" _
                    And InStr("--20--40--45--50--60--62--65--", Trim(dtHdr.Rows(0).Item("Status"))) > 0 _
                    And Val(dtHdr.Rows(0).Item("TeamMode")) = 0 _
                    And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") _
                    And IsDBNull(dtHdr.Rows(0).Item("recApproveDt"))
            btnDelete.Visible = Trim(strpRowID) <> "" _
                    And InStr("--20--40--45--50--60--62--65--", Trim(dtHdr.Rows(0).Item("Status"))) < 1 _
                    And Val(dtHdr.Rows(0).Item("TeamMode")) = 0 _
                    And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            btnQAApproval.Visible = Trim(strpRowID) <> "" _
                    And InStr("--40--45--50--60--62--65--", Trim(dtHdr.Rows(0).Item("Status"))) > 0 _
                    And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "022")
            btnQAApproval.Value = IIf(Not IsDBNull(dtHdr.Rows(0).Item("recApproveDt")), "Dis Approve", "Approve")
            ' ''
            ''And Val(dtHdr.Rows(0).Item("TeamMode")) = 0 _
            blnModifyInspectionDt = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "033")
            Return True
        End Function
#End Region

#Region " Display Data "
#Region " PO Item Details "
        Public Sub DisplayPOItemDetails()
            If Trim(dtHdr.Rows(0).Item("pRowId")) = "" Then Exit Sub

            Dim intTotalColumn, intCartonColumn, intDefectColumn As Integer

            intCartonColumn = 0 : intDefectColumn = 0

            If blnShowCartons Then intCartonColumn = 2 + IIf(int2InspectCartons = 9, 0, 1)
            If blnShowDefects Then intDefectColumn = 3
            intTotalColumn = 13 + IIf(blnUserSelection, IIf(Val(dtHdr.Rows(0).Item("AQLFormula")) = 2, 6, 0), 1) + IIf(blnShowInspectedQty, 3, 0) + intCartonColumn + intDefectColumn

            ' ========= PO Item Details ======================================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' ---- Title --------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' class='BorderLeftSilver BorderTopSilver BorderBottomWhite questions Bold SmallCaps' colspan='" & (intTotalColumn - 1) & "'>&nbsp;PO Details&nbsp;</td>")
            Response.Write("<td nowrap align='right' class='BorderRightSilver BorderTopSilver BorderBottomWhite' valign='middle'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<input id='btnAddPODetails' name='btnAddPODetails' class='InputTopButton AncHomePage' type='button' value='Add' onclick=javascript:OpenPOItemHelp() />")
            End If
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            ' ---- Column Heading -----------------------------------------
            ' Row 1
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap colspan='" & IIf(blnUserSelection, 7, 8) & "' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderBottomWhite Bold XXSmall'>Purchase Order Details</td>")
            Response.Write("<td nowrap colspan='" & IIf(blnShowInspectedQty, 5, 2) & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Item Details</td>")
            If intCartonColumn > 0 Then Response.Write("<td nowrap colspan='" & intCartonColumn & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Carton Details</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Accepted<br />Quantity</td>")
            Response.Write("<td nowrap width='2%' rowspan='2' colspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Further<br />Inspection<br />Required</td>")     ' <br />for Balance<br />Quantity</td>")
            If intDefectColumn > 0 Then Response.Write("<td nowrap colspan='" & intDefectColumn & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Defective Pieces</td>")
            If blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2 Then
                Response.Write("<td nowrap colspan='6' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Inspection<br/>Status</td>")
            End If
            Response.Write("<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Remove")
            If intMode > 0 And dtItemHdr.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRemovePOItem, this.checked)'>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' Row 2
            Response.Write("<tr height='22'>")
            If Not blnUserSelection Then
                Response.Write("<td align='center' valign='middle' nowrap rowspan='2' colspan='2' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>PO<br />No.</td>")
            End If
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' colspan='" & IIf(blnUserSelection, 5, 4) & "' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>Item<br />Reference</td>")
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>Target<br />Date</td>")
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>")
            Response.Write("Order<br />Qty")
            If intMode > 0 Then Response.Write("<br /><IMG style='CURSOR: pointer' onclick='javascript:CopyPOQty()' alt='Copy PO Qty to Available Qty' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/redo.gif' name='imgCopy' TabIndex='83'>")
            Response.Write("</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Inspected<br />Till Date</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Available<br />Quantity</td>")

            If blnShowInspectedQty Then
                Response.Write("<td nowrap colspan='2' rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>To Inspect<br />Quantity</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Inspected<br />Quantity</td>")
            End If

            If intCartonColumn > 0 Then
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Cartons<br />Packed</td>")
                If intCartonColumn > 2 Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>To Inspect<br />Cartons</td>")
                Response.Write("<td nowrap rowspan='" & IIf(intCartonColumn > 2, 1, 2) & "' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Cartons<br />Inspected</td>")
            End If

            If intDefectColumn > 0 Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Critical</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Major</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Minor</td>")
            End If

            If blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2 Then
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Packaging-<br />Appearance<br/>And Labeling</td>")
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Packaging-<br />Measurement,<br/> Weight and<br/>Quantity</td>")
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Barcode</td>")
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>On-Site<br/>Tests</td>")
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Workman-Ship</td>")
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Overall<br />Inspection<br />Result</td>")
            End If
            Response.Write("</tr>")

            ' Row 3
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall' " & IIf(blnShowInspectedQty, "", "style= 'display:none'") & " >")
            Response.Write("<input type='checkbox' id='chkAutoFillQty' name='chkAutoFillQty' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillQty") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, document.Form1.txtInspectedQty, document.Form1.txtToInspectQty, 0)' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall' " & IIf(intCartonColumn > 2, "", "style= 'display:none'") & " >")
            Response.Write("<input type='checkbox' id='chkAutoFillCarton' name='chkAutoFillCarton' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillCarton") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, document.Form1.txtCartonsInspected, document.Form1.txtToInspectCartons, 1)' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
            Response.Write("<input type='checkbox' id='chkAutoFillAcceptedQty' name='chkAutoFillAcceptedQty' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillAcceptedQty") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, document.Form1.txtAcceptedQty, document.Form1.txtAvailableQty, 2)' />")
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' colspan = '2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
            If intMode > 0 And dtItemHdr.Rows.Count > 1 Then
                Response.Write("<input type='checkbox' id='chkAllFurtherInspectionReqd' name='chkAllFurtherInspectionReqd' value='1' onclick='checkAllFurtherInspectionReqd(this.checked)' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")


            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall' " & IIf(intDefectColumn > 0, "", "style= 'display:none'") & " >")
            Response.Write("<input type='text' id='txtCriticalDefectsAllowed' name='txtCriticalDefectsAllowed' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("CritialDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall' " & IIf(intDefectColumn > 0, "", "style= 'display:none'") & " >")
            Response.Write("<input type='text' id='txtMajorDefectsAllowed' name='txtMajorDefectsAllowed' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("MajorDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall' " & IIf(intDefectColumn > 0, "", "style= 'display:none'") & " >")
            Response.Write("<input type='text' id='txtMinorDefectsAllowed' name='txtMinorDefectsAllowed' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("MinorDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -------------------------------------------------------------

            ' ==== Details Band =================================================================================
            Dim blnSizeBreakUP, blnShipToBreakUP, blnShowCommercialInfo As Boolean
            Dim strPONo, strItemRef, strLastPONo, strValue, strValue2, strCaptionConfigPrefix, strUserSelectionAnchor As String
            Dim POStatus, ItemStatus, strToolTip, strItemBody As String
            Dim intTargetFail As Integer
            Dim dblBalToInspect As Double

            strPONo = "" : strLastPONo = "" : strValue = "" : intTargetFail = 0
            POStatus = "" : ItemStatus = "" : strToolTip = "" : strUserSelectionAnchor = ""

            For intLoop = 0 To dtItemHdr.Rows.Count - 1
                strUserSelectionAnchor = "javascript:CallQRItemDetails(" & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("ColorID")) & Chr(34) & ")"
                ' -- Compute Size Break-up string -----------
                blnSizeBreakUP = blnShowSizeQty And Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")) <> ""
                ' And Trim(dtItemHdr.Rows(intLoop).Item("POSizeGroupID")) <> ""
                blnShipToBreakUP = blnShowShipToQty And dtItemHdr.Rows(intLoop).Item("ShipToCount") > 0
                strCaptionConfigPrefix = "76~" & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) < 50, "21", "31") & "~"
                blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015", "301015") & "011") _
                    Or Not CommonFxn.GetOption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015", "301015") & "044")
                ' -------------------------------------------
                ' PO No.
                POStatus = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                strValue = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)

                ItemStatus = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValue2 = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)

                '' strPONo = IIf(Trim(dtItemHdr.Rows(intLoop).Item("PONO")) <> "", Trim(dtItemHdr.Rows(intLoop).Item("PONO")), Trim(dtItemHdr.Rows(intLoop).Item("IIPONO")))

                If Trim(dtItemHdr.Rows(intLoop).Item("PONO")) = "" Then
                    strPONo = Trim(dtItemHdr.Rows(intLoop).Item("IIPONo"))
                Else
                    strPONo = Mid(Trim(dtItemHdr.Rows(intLoop).Item("PONO")), 1, 30)
                    If Len(Trim(dtItemHdr.Rows(intLoop).Item("PONO"))) > 30 Then strPONo &= "..."
                End If

                strItemRef = IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
                If Trim(strItemRef) = "" Then strItemRef = FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtItemHdr.Rows(intLoop).Item("PONO")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("PONO")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("IIPONO")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("POID")), 3) & "<br />"
                If Val(dtItemHdr.Rows(intLoop).Item("POType")) < 50 And Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                If (Val(dtItemHdr.Rows(intLoop).Item("POType")) < 20 Or Val(dtItemHdr.Rows(intLoop).Item("POType")) > 30) And Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), "'", "&#039;")
                Else
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)), "'", "&#039;")
                End If
                If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemBody &= " (" & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")), "'", "&#039;") & ")"
                strItemBody &= "<br /><br />"

                If dtItemHdr.Rows(intLoop).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtItemHdr.Rows(intLoop).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If Trim(dtItemHdr.Rows(intLoop).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ProjectNameDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemHdr.Rows(intLoop).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("POCategoryDescr")), "'", "&#039;") & "<br />"
                If dtItemHdr.Rows(intLoop).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & strValue & "</b></span><br />"
                End If
                If dtItemHdr.Rows(intLoop).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & strValue2 & "</b></span><br />"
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
                ' PO No.
                Response.Write("<td " & strToolTip & " width='1%' align='left' valign='top' class='BorderLeftSilver " & IIf(strLastPONo <> strPONo, "BorderTop", "") & " yellow' " & IIf(blnUserSelection, "style= 'display:none'", "") & "  >")
                If strLastPONo <> strPONo And Trim(POStatus) <> "" Then
                    Response.Write("<img src='" & POStatus & "' title='" & strValue & "' alt='" & strValue & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight " & IIf(strLastPONo <> strPONo, "BorderTop", "") & " yellow'  " & IIf(blnUserSelection, "style= 'display:none'", "") & "  >")
                If strLastPONo <> strPONo Then
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='" & IIf(POStatus = "1" Or POStatus = "C", "questions", "ErrorMessage") & "'>" & strPONo & "</a>")
                End If
                Response.Write("<input type='hidden' name='hdItemRowID' id='hdItemRowID' value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "' />")
                Response.Write("<input type='hidden' name='hdPOItemDtlRowID' id='hdPOItemDtlRowID' value='" & dtItemHdr.Rows(intLoop).Item("POItemDtlRowID") & "' />")
                Response.Write("<input type='hidden' name='hdItemPONo' id='hdItemPONo' value='" & strPONo & "' />")
                Response.Write("<input type='hidden' name='hdMRName' id='hdMRName' value='" & Replace(dtItemHdr.Rows(intLoop).Item("MRName"), "'", "&#39;") & "' />")
                Response.Write("&nbsp;</td>")

                ' Hot Status
                Response.Write("<td " & strToolTip & " nowrap width='1%' align='right' valign='top' class='BorderLeftSilver BorderTop yellow'>")
                Response.Write("<img alt='Set Item Visibility' src='" & POFxn.GetPOItemVisibilityIcon(Val(dtItemHdr.Rows(intLoop).Item("HotStatus"))) & "' />")
                Response.Write("</td>")

                ' Item Reference
                Response.Write("<td " & strToolTip & " nowrap width='1%' align='right' valign='top' class='BorderTop yellow'>")
                If Trim(ItemStatus) <> "" Then
                    Response.Write("<img src='" & ItemStatus & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                strValue2 = ""
                If Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strValue2 &= Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef"))
                strValue = strValue2
                If Trim(strValue2) <> "" Then strValue &= " ("
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strValue &= Trim(dtItemHdr.Rows(intLoop).Item("ItemNo"))
                Else
                    strValue &= FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)
                End If
                If Trim(strValue2) <> "" Then strValue &= ")"
                If Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr"))
                If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                If Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")) = "" And Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr")) <> "" Then
                    strValue &= ", " & Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr"))
                End If

                Response.Write("<td " & strToolTip & " nowrap colspan='2' align='left' valign='top' class='BorderRight BorderTop yellow'>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='" & IIf(ItemStatus = "1", "questions", "ErrorMessage") & "'>")
                Response.Write(strValue)
                Response.Write("<input type='hidden' name='hdItemRefNo' id='hdItemRefNo' value='" & strValue & "' />")
                Response.Write("</a>&nbsp;</td>")

                If blnUserSelection Then
                    ' Item Description
                    strValue = Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr"))
                    If Trim(strValue) = "" Then strValue = Trim(dtItemHdr.Rows(intLoop).Item("ItemDescr"))
                    Response.Write("<td " & strToolTip & " nowrap align='left' valign='top' class='BorderRight BorderTop yellow'>")
                    Response.Write("<a href='" & strUserSelectionAnchor & "' class='AncHomePage'>" & strValue & "</a>&nbsp;</td>")
                End If

                ' Target Date
                If Not IsDBNull(dtItemHdr.Rows(0).Item("EstimatedDt")) Then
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

                Response.Write("<td " & strToolTip & " nowrap align='center' valign='middle' class='BorderRight BorderTop questions yellow'>")
                If Trim(dtItemHdr.Rows(intLoop).Item("POTnARowID")) = "" Then
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
                    intTargetFail = 0
                Else
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POItemDtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302016000", "301016000") & Chr(34) & ")' class='" & IIf(dtItemHdr.Rows(intLoop).Item("TnANotDoneCount") > 0, "ErrorMessage", "questions") & "'>")
                    intTargetFail = IIf(dtItemHdr.Rows(intLoop).Item("TnANotDoneCount") > 0, 1, 0)
                End If
                Response.Write(strValue)
                Response.Write("</a>")
                Response.Write("<input type='hidden' name='hdTarget' id='hdTarget' value='" & intTargetFail & "' />")
                Response.Write("<input type='hidden' name='hdPOStatus' id='hdPOStatus' value='" & dtItemHdr.Rows(intLoop).Item("POItemStatus") & "' />")

                If iRule_POTnATargetDate < 1 Then
                    strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt"))
                ElseIf iRule_POTnATargetDate < 2 Then
                    strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("LatestDelDt"))
                ElseIf iRule_POTnATargetDate < 3 Then
                    strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ETD"))
                Else : strValue = ""
                End If
                Response.Write("<input type='hidden' name='hdTnAEndDt' id='hdTnAEndDt' value='" & strValue & "' />")
                Response.Write("&nbsp;</td>")

                ' Order Qty
                Response.Write("<td " & strToolTip & " align='right' valign='middle' class='BorderRight BorderTop yellow'>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
                Response.Write(Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "</a>")
                Response.Write("<input type='hidden' name='hdOrderQty' id = 'hdOrderQty' value='" & dtItemHdr.Rows(intLoop).Item("OrderQty") & "' >")
                Response.Write("</td>")

                ' Inspected-T-D
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop questext2 yellow'>")
                If dtItemHdr.Rows(intLoop).Item("OtherQualityReportCount") > 0 Then
                    Response.Write("<a class='AncHomePage' href=javascript:CallForm('HIS','" & dtItemHdr.Rows(intLoop).Item("POItemDtlRowID") & "','" & dtHdr.Rows(0).Item("ActivityID") & "')>")
                End If
                Response.Write("" & Format(dtItemHdr.Rows(intLoop).Item("EarlierInspected"), "0.####") & "</a>")
                Response.Write("<input type='hidden' name='hdEarlierInspected' id = 'hdEarlierInspected' value='" & dtItemHdr.Rows(intLoop).Item("EarlierInspected") & "' >")
                Response.Write("</td>")

                ' Available Qty
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop ##' id='tdSzHd" & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & "'>")
                strValue = "<input type='text' id='txtAvailableQty' name='txtAvailableQty' " & _
                   " value='" & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "0.####") & "' " & _
                   " class='InputNoBorder questions' " & _
                   " " & IIf(intMode = 0 Or blnSizeBreakUP Or blnShipToBreakUP, " readonly ", " onchange='CalculateTotalAvailableQty(this)' ") & " " & _
                   " " & IIf((blnSizeBreakUP Or blnShipToBreakUP) And False, " onfocus='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", 1)' ", "") & " " & _
                   " " & IIf(blnSizeBreakUP Or blnShipToBreakUP, " onclick='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", -1)' ", "") & " " & _
                   " style='width: 100%;text-align:right; background-color: transparent; " & _
                       " " & IIf(dtItemHdr.Rows(intLoop).Item("AvailableQty") > (dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected")), "color:#ef5518", "") & "' " & _
                   "/>"
                Response.Write(strValue)
                Response.Write("<input type='hidden' id='hdSizeBreakUP' name='hdSizeBreakUP' value='" & IIf(blnSizeBreakUP, "1", "0") & "' />")
                Response.Write("<input type='hidden' id='hdShipToBreakUP' name='hdShipToBreakUP' value='" & IIf(blnShipToBreakUP, "1", "0") & "' />")
                Response.Write("<input type='hidden' id='hdSizeWiseQty' name='hdSizeWiseQty' value='' />")
                Response.Write("</td>")

                ' Sample Size Code
                Response.Write("<td width='1%' align='right' valign='middle' class='BorderTop yellow' " & IIf(blnShowInspectedQty, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtItemSampleSizeCodeDescr' name='txtItemSampleSizeCodeDescr' class='InputNoBorder questext2 yellow' readonly value='" & dtItemHdr.Rows(intLoop).Item("SampleSizeDescr") & "' style='width:20px;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") <> 1, "visibility:hidden", "") & "' />")
                Response.Write("<input type='hidden' id='hdItemSampleCodeID' name='hdItemSampleCodeID' value='" & dtItemHdr.Rows(intLoop).Item("SampleCodeID") & "' />")
                Response.Write("</td>")

                ' To Inspect Qty
                Response.Write("<td width='1%' align='right' valign='middle' class='BorderRight BorderTop yellow' " & IIf(blnShowInspectedQty, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtToInspectQty' name='txtToInspectQty' class='InputNoBorder questext2 yellow'  readonly value='" & Format(dtItemHdr.Rows(intLoop).Item("Allowedinspectionqty"), "0.####") & "' style='width: 50px;text-align:right' />")
                Response.Write("</td>")

                ' Inspected Qty
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop' " & IIf(blnShowInspectedQty, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtInspectedQty' name='txtInspectedQty' class='InputNoBorder questext2' " & IIf(intMode > 0 And dtHdr.Rows(0).Item("AutoFillQty") = 0, " ", "readonly") & " onchange='CalculateTotalInspectedQty(this)' value='" & Format(dtItemHdr.Rows(intLoop).Item("InspectedQty"), "0.####") & "' style='width: 100%;text-align:right;" & IIf(dtItemHdr.Rows(intLoop).Item("Allowedinspectionqty") > dtItemHdr.Rows(intLoop).Item("InspectedQty"), "Color:#ef5518'", "'") & " />")
                Response.Write("</td>")


                ' ------------- Cartons ---------------------------------------

                ' Cartons Packed
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop' " & IIf(intCartonColumn > 0, "", "style= 'display:none'") & " >")
                Dim dblCarton As Double
                If Val(dtItemHdr.Rows(intLoop).Item("CartonsPacked")) = 0 Then
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("SampleRqstHdrlRowID")) And dtItemHdr.Rows(intLoop).Item("MstPackQty") <> 0 Then
                        dblCarton = Val(Val(dtItemHdr.Rows(intLoop).Item("OrderQty")) / Val(dtItemHdr.Rows(intLoop).Item("MstPackQty")))
                    End If
                Else
                    dblCarton = dtItemHdr.Rows(intLoop).Item("CartonsPacked")
                End If
                Response.Write("<input type='text' id='txtCartonsPacked' name='txtCartonsPacked' class='InputNoBorder questext2' " & IIf(intMode > 0, " onchange='CalculateTotalCartonsPacked(this)' ", "readonly") & " value='" & Format(dblCarton, "##0.##") & "' style='width: 100%;text-align:right' />")
                dblCarton = 0
                Response.Write("</td>")

                ' To Inspect Cartons
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop yellow' " & IIf(intCartonColumn > 2, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtToInspectCartons' name='txtToInspectCartons' class='InputNoBorder questext2 yellow' readonly value='" & dtItemHdr.Rows(intLoop).Item("AllowedCartonInspection") & "' style='width: 100%;text-align:right' />")
                Response.Write("</td>")

                ' Cartons Inspected
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop' " & IIf(intCartonColumn > 0, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtCartonsInspected' name='txtCartonsInspected' class='InputNoBorder questext2' " & IIf(intMode > 0 And (dtHdr.Rows(0).Item("AutoFillCarton") = 0 Or intCartonColumn < 3), "", "readonly") & " onchange='CalculateTotalCartonsInspected(this)' value='" & dtItemHdr.Rows(intLoop).Item("CartonsInspected") & "' style='width: 100%;text-align:right;" & IIf(dtItemHdr.Rows(intLoop).Item("AllowedCartonInspection") > dtItemHdr.Rows(intLoop).Item("CartonsInspected"), "Color:#ef5518", "") & "' />")
                Response.Write("</td>")

                ' -------------------------------------------------------------

                ' Accepted Qty
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop'>")
                strValue = "<input type='text' id='txtAcceptedQty' name='txtAcceptedQty' " & _
                    " value='" & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "0.####") & "' onchange='CalculateTotalAcceptedQty(this)' " & _
                    " class='InputNoBorder questions' " & _
                    " " & IIf(intMode = 0 Or blnSizeBreakUP Or blnShipToBreakUP Or dtHdr.Rows(0).Item("AutoFillAcceptedQty") > 0, " readonly ", "") & " " & _
                    " " & IIf(blnSizeBreakUP Or blnShipToBreakUP, " onclick='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", -1)' ", "") & " " & _
                    " " & IIf((blnSizeBreakUP Or blnShipToBreakUP) And False, " onclick='javascript:OpenSizeBreakup(" & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")) & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & ", " & Chr(34) & intLoop & Chr(34) & ")' ", "") & " " & _
                    " style='width: 100%;text-align:right; " & _
                        " " & IIf(dtItemHdr.Rows(intLoop).Item("AcceptedQty") > (dtItemHdr.Rows(intLoop).Item("AvailableQty")), "color:#ef5518", "") & "' " & _
                    "/>"
                Response.Write(strValue)
                Response.Write("</td>")

                ' Further Inspection Reqd
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop'>&nbsp;")
                Response.Write("<input type='hidden' id='hdFurtherInspectionReqd' name='hdFurtherInspectionReqd' value='" & dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") & "' />")
                Response.Write("<input type='checkbox' id='chkFurtherInspectionReqd' name='chkFurtherInspectionReqd' " & IIf(intMode > 0, " ", " disabled ") & " " & IIf(dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") > 0, " checked ", "") & " value='1' onclick='SetFurtherInspectionReqd(" & intLoop & ")'>")
                Response.Write("</td>")

                ' Balance to Inspect
                dblBalToInspect = dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected") - dtItemHdr.Rows(intLoop).Item("AcceptedQty")
                Response.Write("<td width='1%' align='right' valign='middle' class='BorderRight BorderTop'>")
                Response.Write("<input type='text' id='txtBalToInspectQty' name='txtBalToInspectQty' class='InputNoBorder questext2' readonly " _
                    & " value='" & IIf(dblBalToInspect > 0, Format(dblBalToInspect, "0.####"), "") & "' " _
                    & " style='width:60px;text-align:right; " _
                    & " " & IIf(dblBalToInspect > 0 And dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") < 1, "color:#ef5518", "") & "' />")
                Response.Write("</td>")

                ' ------------- Defects ---------------------------------------
                ' Critical Defects
                strUserSelectionAnchor = IIf(blnUserSelection, strUserSelectionAnchor, "javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")")
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop' " & IIf(intDefectColumn > 0, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtAncCriticalDefect' name='txtAncCriticalDefect' readonly " _
                   & " onclick='" & strUserSelectionAnchor & "' " _
                   & " value='" & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefect"), "0") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "/" & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed"), "0"), "") & "' " _
                   & " class='InputNoBorder AncHomePage' style='width: 100%;text-align:center;cursor:pointer;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1 And dtItemHdr.Rows(intLoop).Item("CriticalDefect") > dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed"), "Color:#ef5518", "") & "' />")
                Response.Write("<input type='hidden' id='hdItemCriticalDefect' name='hdItemCriticalDefect' value='" & dtItemHdr.Rows(intLoop).Item("CriticalDefect") & "' />")
                Response.Write("<input type='hidden' id='hdItemCriticalDefectsAllowed' name='hdItemCriticalDefectsAllowed' value='" & dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed") & "' />")
                ' Response.Write("<a href='javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")' class='AncHomePage'>" & dtItemHdr.Rows(intLoop).Item("CriticalDefect") & "</a>")
                Response.Write("</td>")

                ' Major Defects
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop' " & IIf(intDefectColumn > 0, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtAncMajorDefect' name='txtAncMajorDefect' readonly " _
                   & " onclick='" & strUserSelectionAnchor & "' " _
                   & " value='" & Format(dtItemHdr.Rows(intLoop).Item("MajorDefect"), "0") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "/" & Format(dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed"), "0"), "") & "' " _
                   & " class='InputNoBorder AncHomePage' style='width: 100%;text-align:center;cursor:pointer;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1 And dtItemHdr.Rows(intLoop).Item("MajorDefect") > dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed"), "Color:#ef5518", "") & "' />")
                Response.Write("<input type='hidden' id='hdItemMajorDefect' name='hdItemMajorDefect' value='" & dtItemHdr.Rows(intLoop).Item("MajorDefect") & "' />")
                Response.Write("<input type='hidden' id='hdItemMajorDefectsAllowed' name='hdItemMajorDefectsAllowed' value='" & dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed") & "' />")
                ' Response.Write("<a href=javascript:openSkuDefects('" & dtItemHdr.Rows(intLoop).Item("pRowId") & "','" & strpRowID & "'," & intLoop & ")  class='AncHomePage'>" & dtItemHdr.Rows(intLoop).Item("MajorDefect") & "</a>")
                Response.Write("</td>")

                ' Minor Defects
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop' " & IIf(intDefectColumn > 0, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtAncMinorDefect' name='txtAncMinorDefect' readonly " _
                   & " onclick='" & strUserSelectionAnchor & "' " _
                   & " value='" & Format(dtItemHdr.Rows(intLoop).Item("MinorDefect"), "0") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "/" & Format(dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed"), "0"), "") & "' " _
                   & " class='InputNoBorder AncHomePage' style='width: 100%;text-align:center;cursor:pointer;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1 And dtItemHdr.Rows(intLoop).Item("MinorDefect") > dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed"), "Color:#ef5518", "") & "' />")
                Response.Write("<input type='hidden' id='hdItemMinorDefect' name='hdItemMinorDefect' value='" & dtItemHdr.Rows(intLoop).Item("MinorDefect") & "' />")
                Response.Write("<input type='hidden' id='hdItemMinorDefectsAllowed' name='hdItemMinorDefectsAllowed' value='" & dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed") & "' />")
                ' Response.Write("<a href=javascript:openSkuDefects('" & dtItemHdr.Rows(intLoop).Item("pRowId") & "','" & strpRowID & "'," & intLoop & ")  class='AncHomePage'>" & dtItemHdr.Rows(intLoop).Item("MinorDefect") & "</a>")
                Response.Write("</td>")
                ' -------------------------------------------------------------

                ' ---------------Inspection Status ----------------------------
                ' PKG Appearance And Labeling
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("PKG_App_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext' " & IIf(blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2, "", "style= 'display:none'") & " >")
                Response.Write("<a href='" & strUserSelectionAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' PKG Measurement
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("PKG_Me_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext' " & IIf(blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2, "", "style= 'display:none'") & " >")
                Response.Write("<a href='" & strUserSelectionAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' Barcode
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("Barcode_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext' " & IIf(blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2, "", "style= 'display:none'") & " >")
                Response.Write("<a href='" & strUserSelectionAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' On-Site Test_
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("OnSiteTest_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext' " & IIf(blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2, "", "style= 'display:none'") & " >")
                Response.Write("<a href='" & strUserSelectionAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' WorkmanShip
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("WorkmanShip_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext' " & IIf(blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2, "", "style= 'display:none'") & " >")
                Response.Write("<a href='" & strUserSelectionAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' Overall
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("Overall_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext bold' " & IIf(blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2, "", "style= 'display:none'") & " >")
                Response.Write("<a href='" & strUserSelectionAnchor & "' class='AncHomePage'>" & strValue & "</a>&nbsp;</td>")

                ' -------------------------------------------------------------

                ' Remove Columns
                Response.Write("<td align='center' valign='middle' class='BorderRightSilver BorderTop'>&nbsp;")
                If intMode > 0 Then Response.Write("<input type='checkbox' id='chkRemovePOItem' name='chkRemovePOItem' " & IIf(dtItemHdr.Rows(intLoop).Item("RemoveFlag") > 0, " checked ", "") & " value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'>")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")

                If blnSizeBreakUP Or blnShipToBreakUP Then
                    Response.Write("<tr id='trSzRow" & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & "' style='display: none'>")
                    Response.Write("<td colspan='" & IIf(blnUserSelection, 5, 2) & "' align='left' valign='top' class='BorderLeftSilver BorderTop BorderRight yellow'>&nbsp;</td>")
                    If (Not blnUserSelection) Then
                        Response.Write("<td colspan='4' align='left' valign='top' class='BorderLeftSilver BorderRight yellow'>&nbsp;</td>")
                    End If
                    Response.Write("<td nowrap colspan='" & IIf(blnShowInspectedQty, 8, 5) + intCartonColumn & "' align='right' valign='top' class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver'>")
                    If blnSizeBreakUP And blnShipToBreakUP Then
                        DisplayPOItemShipToSizeDetails(Trim(dtHdr.Rows(0).Item("ActivityID")), Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")), Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")), Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")), dtHdr.Rows(0).Item("AutoFillAcceptedQty"), intLoop)
                    ElseIf blnSizeBreakUP And Not blnShipToBreakUP Then
                        DisplayPOItemSizeDetails(Trim(dtHdr.Rows(0).Item("ActivityID")), Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")), Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")), Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), dtHdr.Rows(0).Item("AutoFillAcceptedQty"), intLoop)
                    ElseIf Not blnSizeBreakUP And blnShipToBreakUP Then
                        DisplayPOItemShipToDetails(Trim(dtHdr.Rows(0).Item("ActivityID")), Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")), Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")), Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), dtHdr.Rows(0).Item("AutoFillAcceptedQty"), intLoop)
                    End If
                    Response.Write("</td>")
                    Response.Write("<td colspan='" & (3 + IIf(blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2, 6, 0) + intDefectColumn) & "' align='left' valign='top' class='BorderTop BorderRightSilver'>&nbsp;</td>")
                    Response.Write("</tr>")
                End If
                strLastPONo = strPONo
            Next
            ' ===================================================================================================

            ' ---- Footer -------------------------------------------------
            If dtItemHdr.Rows.Count > 0 Then
                Response.Write("<tr>")
                Response.Write("<td colspan='" & IIf(blnUserSelection, 8, 9) & "' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>Summary:&nbsp;&nbsp;&nbsp;</td>")
                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                Response.Write("<input type='text' id='txtTotalAvailableQty' name='txtTotalAvailableQty' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AvailableQty"), "0.####") & "' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                Response.Write("<td width='1%' class='silver Bold XXSmall' align='right' valign='middle' " & IIf(blnShowInspectedQty, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtSampleSizeCodeDescr' name='txtSampleSizeCodeDescr' class='InputNoBorder silver questext2 XXSmall Bold' readonly value='" & dtHdr.Rows(0).Item("SampleSizeDescr") & "' style='width:20px;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden", "") & "' />")
                Response.Write("<input type='hidden' id='hdSampleCodeID' name='hdSampleCodeID' value='" & dtHdr.Rows(0).Item("SampleCodeID") & "' />")
                Response.Write("</td>")
                Response.Write("<td width='1%' class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' " & IIf(blnShowInspectedQty, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtSampleSizeCodeQty' name='txtSampleSizeCodeQty' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AllowedInspectionQty"), "0.####") & "' style='width:50px;text-align:right' onChange='javascript:CalculateToInspectQty()' />")
                Response.Write("</td>")
                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' " & IIf(blnShowInspectedQty, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtTotalInspectedQty' name='txtTotalInspectedQty' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("InspectedQty"), "0.####") & "' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' ------------- Cartons ---------------------------------------
                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' " & IIf(intCartonColumn > 0, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtTotalCartonsPacked' name='txtTotalCartonsPacked' class='InputNoBorder silver questext2 XXSmall Bold' readonly " & IIf(intMode > 0, " onchange='checkInteger(this,0)' ", " readOnly ") & " value='" & Format(dtHdr.Rows(0).Item("CartonsPacked"), "0") & "' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' " & IIf(intCartonColumn > 2, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtTotalToInspectCartons' name='txtTotalToInspectCartons' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AllowedCartonInspection"), "0") & "' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' " & IIf(intCartonColumn > 0, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtTotalInspectedCartons' name='txtTotalInspectedCartons' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("CartonsInspected"), "0") & "' style='width:100%;text-align:right' />")
                Response.Write("</td>")
                ' -------------------------------------------------------------

                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                Response.Write("<input type='text' id='txtTotalAcceptedQty' name='txtTotalAcceptedQty' class='InputNoBorder silver questext2 XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AcceptedQty"), "0.####") & "' style='width:100%;text-align:right' />")
                Response.Write("</td>")
                Response.Write("<td colspan='2' class='silver BorderRightWhite Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")

                ' ------------- Defects ---------------------------------------
                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' " & IIf(intDefectColumn, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtTotalCritical' name='txtTotalCritical' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("CriticalDefect"), "0") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed"), "Color:#ef5518;", "") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
                Response.Write("</td>")

                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' " & IIf(intDefectColumn, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtTotalMajor' name='txtTotalMajor' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("MajorDefect"), "0") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed"), "Color:#ef5518;", "") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
                Response.Write("</td>")

                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' " & IIf(intDefectColumn, "", "style= 'display:none'") & " >")
                Response.Write("<input type='text' id='txtTotalMinor' name='txtTotalMinor' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("MinorDefect"), "0") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed"), "Color:#ef5518;", "") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
                Response.Write("</td>")

                ' -------------------------------------------------------------
                Response.Write("<td colspan = '" & (1 + IIf(blnUserSelection AndAlso Val(dtHdr.Rows(0).Item("AQLFormula")) = 2, 6, 0)) & "' class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------

            ' ------------- Legends ---------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  colspan='" & intTotalColumn & "' nowrap align='left' class='BorderTopSilver questext2'>")
            Response.Write("&nbsp;<img alt='Open' src=' " & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue) & "' />&nbsp;Open;&nbsp;")
            Response.Write("&nbsp;<img alt='Cancel' src=' " & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;Cancel;&nbsp;")
            Response.Write("&nbsp;<img alt='Closed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue) & "' />&nbsp;Closed&nbsp;")

            Response.Write("<input type='hidden' id='hdShipToList' name='hdShipToList' value='" & GetShipToList() & "'/>")
            Response.Write("<input type='button' id='btnSaveShipToList' name='btnSaveShipToList' value='' style='width:0px; height:0px; display:none;' onclick='javascript:CopyPOQtyNow()' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            'Response.Write("<tr><td colspan='" & intTotalColumn & "' class='NinePX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Private Sub DisplayPOItemSizeDetails(ByVal strActID As String, ByVal strPOItemHdrRowID As String, ByVal strPOItemDtlRowID As String, ByVal strQRPODtlRowID As String, ByVal intAutoFillAcceptedQty As Integer, ByVal intRow As Integer)
            Dim intSzLoop As Integer
            Dim strSql As String
            Dim dtPOSzDtl As DataTable
            Dim dblAvailQty, dblAcceptQty As Double

            ' -- Load Data -----------------------------------------------------
            strSql = " Select POSz.ItemSizeID as SizeID, gdSz.SizeGroupDescr, " & _
                " Sum(gdHdrSz.OrderQty * POItemDtl.QtySet) As OrderQty, " & _
                " ISNULL((Select SUM(Case " & _
                " 			When QRHdr.Status in ('00','10') Then POHSz.OrderQty " & _
                " 			When QRHdr.Status in ('40','45','50') Then QRSz.AcceptedQty " & _
                " 		Else QRSz.AvailableQty End) As EarlierInspected " & _
                " 	From QRPOItemSizeDtl QRSz " & _
                " 	Inner Join QRPOItemDtl QRDtl on QRDtl.pRowID = QRSz.QRPOItemDtlID " & _
                " 	Inner Join QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID " & _
                " 	        And QRHdr.ActivityID = '" & strActID & "' " & _
                "           And QRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	Inner Join POItemDtl PODtl on PODtl.pRowID = QRDtl.POItemDtlRowID " & _
                " 	Inner Join POItemHdrSizeDtl POHSz on POHSz.POItemHdrID = PODtl.POItemHdrID And POHSz.SizeID = QRSz.SizeID " & _
                " 	Where QRDtl.POItemDtlRowID = '" & strPOItemDtlRowID & "' " & _
                " 	        And QRDtl.pRowID <> '" & strQRPODtlRowID & "' " & _
                " 	        And QRSz.SizeID = POSz.ItemSizeID),0) As EarlierInspected, " & _
                " 0 As AvailableQty, 0 as AcceptedQty " & _
                " From POItemDtlSizeDtl POSz " & _
                " Inner Join POItemDtl POItemDtl On POItemDtl.pRowID = POSz.POItemDtlID " & _
                " Inner Join GenSizeGroupMst gdSz On gdSz.pRowID = POSz.ItemSizeID " & _
                " Inner Join POItemHdrSizeDtl gdHdrSz On gdHdrSz.POItemHdrID = POSz.POItemHdrID " & _
                " 		And gdHdrSz.SizeID = POSz.SetSizeID " & _
                " Where POSz.POItemHdrID = '" & strPOItemHdrRowID & "' " & _
                "           And POSz.POItemDtlID = '" & strPOItemDtlRowID & "' " & _
                " Group by POSz.ItemSizeID, gdSz.SizeGroupDescr "
            DataSet = CommonFxn.GetData(strSql)
            dtPOSzDtl = DataSet.Tables(0)
            ' ------------------------------------------------------------------

            ' -- Putting Heading -----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", 0)'>x</a>")
            Response.Write("</td>")
            Response.Write("<td width='19%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Size</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Order<br />Quantity</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Inspected<br />Till Date</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Available<br />Quantity</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall'>Accepted<br />Quantity</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Putting Data --------------------------------------------------
            For intSzLoop = 0 To dtPOSzDtl.Rows.Count - 1

                dblAvailQty = FrontObject.ComputeDataTable(dtSize, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And SizeID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")
                dblAcceptQty = FrontObject.ComputeDataTable(dtSize, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And SizeID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")

                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td align='right' valign='top' nowrap class='BorderLeft BorderRight BorderBottom questions XXSmall yellow'>")
                Response.Write("&nbsp;" & (intSzLoop + 1) & ".&nbsp;")
                Response.Write("<input id='hdSzSizeID" & strPOItemDtlRowID & "' name='hdSzSizeID" & strPOItemDtlRowID & "' type='hidden' value='" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' onfocus='alert(this.id)' />")
                Response.Write("<input id='hdSzShipToID" & strPOItemDtlRowID & "' name='hdSzShipToID" & strPOItemDtlRowID & "' type='hidden' value='' />")
                Response.Write("&nbsp;</td>")

                ' Size Descr
                Response.Write("<td align='left' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall yellow'>" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeGroupDescr")) & "</td>")

                ' Order Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall yellow'>")
                Response.Write("<input id='txtSzOrderQty" & strPOItemDtlRowID & "' name='txtSzOrderQty" & strPOItemDtlRowID & "' type='text' value='" & Format(dtPOSzDtl.Rows(intSzLoop).Item("OrderQty"), "##0") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                ' Inspected Earlier
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall yellow'>")
                Response.Write("<input id='txtSzInspEarlier" & strPOItemDtlRowID & "' name='txtSzInspEarlier" & strPOItemDtlRowID & "' type='text' value='" & Format(dtPOSzDtl.Rows(intSzLoop).Item("EarlierInspected"), "##0") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                ' Available  Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                Response.Write("<input type='text' id='txtSzAvailableQty" & strPOItemDtlRowID & "' name='txtSzAvailableQty" & strPOItemDtlRowID & "' " _
                    & " value='" & Format(dblAvailQty, "##0") & "' " _
                    & " " & IIf(intMode > 0, " ", " readonly ") & " " _
                    & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intSzLoop & ", " & intRow & ", 0)' " _
                    & " class='InputNoBorder XXSmall questions' style='width:100%; text-align:Right; " _
                    & " " & IIf(dblAvailQty > dtPOSzDtl.Rows(intSzLoop).Item("OrderQty") - dtPOSzDtl.Rows(intSzLoop).Item("EarlierInspected"), "color:Red;", "") & "' " _
                    & " TabIndex='" & (10 + intSzLoop) & "'/>")
                Response.Write("</td>")

                ' Accepted  Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtSzAcceptedQty" & strPOItemDtlRowID & "' name='txtSzAcceptedQty" & strPOItemDtlRowID & "' " _
                    & " value='" & Format(IIf(intAutoFillAcceptedQty = 0, dblAcceptQty, dblAvailQty), "##0") & "' " _
                    & " " & IIf(intMode > 0 And intAutoFillAcceptedQty = 0, "", " readonly ") & " " _
                    & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intSzLoop & ", " & intRow & ", 1)' " _
                    & " class='InputNoBorder XXSmall questext2' style='width:100%; text-align:Right; " _
                    & " " & IIf(intAutoFillAcceptedQty = 0 And dblAvailQty > dblAvailQty, "color:Red;", "") & "' " _
                    & " TabIndex='" & (10 + intSzLoop) & "'/>")
                Response.Write("</td>")

                Response.Write("</tr>")
            Next
            ' ------------------------------------------------------------------
            Response.Write("</table>")

            'arrParamString = Split(Trim(strSizeWiseBreakup), "|")
            'For intszLoop = 0 To arrParamString.Length - 1
            '    arrRow = Split(arrParamString(intszLoop), "~")
            '    If arrRow.Length < 2 Then ReDim Preserve arrRow(1)
            '    dRow = dtPOSzDtl.Select("SizeID = '" & arrRow(0) & "' ")
            '    If dRow.Length > 0 Then
            '        dRow(0).Item("AvailableQty") += Val(arrRow(1))
            '        dRow(0).Item("AcceptedQty") += Val(arrRow(2))
            '    End If
            'Next

        End Sub
        Private Sub DisplayPOItemShipToDetails(ByVal strActID As String, ByVal strPOItemHdrRowID As String, ByVal strPOItemDtlRowID As String, ByVal strQRPODtlRowID As String, ByVal intAutoFillAcceptedQty As Integer, ByVal intRow As Integer)
            Dim intSzLoop As Integer
            Dim strSql As String
            Dim dtPOSzDtl As DataTable
            Dim dblAvailQty, dblAcceptQty As Double

            ' -- Load Data -----------------------------------------------------
            strSql = " Select POShp.ShipToID, gdShp.ShipToSeq, ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End), " & _
                " (POShp.OrderQty * POItemDtl.QtySet) As OrderQty, " & _
                " ISNULL((Select SUM(Case When QRHdr.Status in ('00', '10') Then POHShp.OrderQty " & _
                " 			When QRHdr.Status in ('40','45','50') Then QRShp.AcceptedQty " & _
                " 			Else QRShp.AvailableQty End) As EarlierInspected " & _
                " 	From QRPOItemShipToDtl QRShp " & _
                " 	Inner Join QRPOItemDtl QRDtl on QRDtl.pRowID = QRShp.QRPOItemDtlID " & _
                " 	Inner Join QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID And QRHdr.ActivityID = '" & strActID & "' " & _
                "                   And QRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	Inner Join POItemDtl PODtl on PODtl.pRowID = QRDtl.POItemDtlRowID " & _
                " 	Inner Join POItemHdrShipToDtl POHShp on POHShp.POItemHdrID = PODtl.POItemHdrID And POHShp.ShipToID = QRShp.ShipToID " & _
                " 	Where QRDtl.POItemDtlRowID = POItemDtl.pRowID And QRDtl.pRowID <> '" & strQRPODtlRowID & "' " & _
                " 		And QRShp.ShipToID = POShp.ShipToID),0) As EarlierInspected, " & _
                " 0 As AvailableQty, 0 as AcceptedQty " & _
                " From POItemHdrShipToDtl POShp " & _
                " Inner Join POItemDtl POItemDtl On POItemDtl.pRowID = '" & strPOItemDtlRowID & "' And POItemDtl.POItemHdrID = POShp.POItemHdrID " & _
                " Inner Join AssoAddress gdShp On gdShp.pRowID = POShp.ShipToID " & _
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
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", 0)'>x</a>")
            Response.Write("</td>")
            Response.Write("<td width='19%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Ship To</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Order<br />Quantity</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Inspected<br />Till Date</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Available<br />Quantity</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall'>Accepted<br />Quantity</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Putting Data --------------------------------------------------
            For intSzLoop = 0 To dtPOSzDtl.Rows.Count - 1

                dblAvailQty = FrontObject.ComputeDataTable(dtShipTo, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And ShipToID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("ShipToID")) & "' ")
                dblAcceptQty = FrontObject.ComputeDataTable(dtShipTo, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And ShipToID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("ShipToID")) & "' ")

                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td align='right' valign='top' nowrap class='BorderLeft BorderRight BorderBottom questions XXSmall yellow'>")
                Response.Write("&nbsp;" & (intSzLoop + 1) & ".&nbsp;")
                Response.Write("<input id='hdSzShipToID" & strPOItemDtlRowID & "' name='hdSzShipToID" & strPOItemDtlRowID & "' type='hidden' value='" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("ShipToID")) & "' />")
                Response.Write("<input id='hdSzSizeID" & strPOItemDtlRowID & "' name='hdSzSizeID" & strPOItemDtlRowID & "' type='hidden' value='' />")
                Response.Write("&nbsp;</td>")

                ' Size Descr
                Response.Write("<td align='left' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall yellow'>" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("ShipToDescr")) & "</td>")

                ' Order Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall yellow'>")
                Response.Write("<input id='txtSzOrderQty" & strPOItemDtlRowID & "' name='txtSzOrderQty" & strPOItemDtlRowID & "' type='text' value='" & Format(dtPOSzDtl.Rows(intSzLoop).Item("OrderQty"), "##0") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                ' Inspected Earlier
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall yellow'>")
                Response.Write("<input id='txtSzInspEarlier" & strPOItemDtlRowID & "' name='txtSzInspEarlier" & strPOItemDtlRowID & "' type='text' value='" & Format(dtPOSzDtl.Rows(intSzLoop).Item("EarlierInspected"), "##0") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                ' Available  Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                Response.Write("<input type='text' id='txtSzAvailableQty" & strPOItemDtlRowID & "' name='txtSzAvailableQty" & strPOItemDtlRowID & "' " _
                    & " value='" & Format(dblAvailQty, "##0") & "' " _
                    & " " & IIf(intMode > 0, " ", " readonly ") & " " _
                    & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intSzLoop & ", " & intRow & ", 0)' " _
                    & " class='InputNoBorder XXSmall questions' style='width:100%; text-align:Right; " _
                    & " " & IIf(dblAvailQty > dtPOSzDtl.Rows(intSzLoop).Item("OrderQty") - dtPOSzDtl.Rows(intSzLoop).Item("EarlierInspected"), "color:Red;", "") & "' " _
                    & " TabIndex='" & (10 + intSzLoop) & "'/>")
                Response.Write("</td>")

                ' Accepted  Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                Response.Write("<input type='text' id='txtSzAcceptedQty" & strPOItemDtlRowID & "' name='txtSzAcceptedQty" & strPOItemDtlRowID & "' " _
                    & " value='" & Format(IIf(intAutoFillAcceptedQty = 0, dblAcceptQty, dblAvailQty), "##0") & "' " _
                    & " " & IIf(intMode > 0 And intAutoFillAcceptedQty = 0, "", " readonly ") & " " _
                    & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & intSzLoop & ", " & intRow & ", 1)' " _
                    & " class='InputNoBorder XXSmall questions' style='width:100%; text-align:Right; " _
                    & " " & IIf(intAutoFillAcceptedQty = 0 And dblAvailQty > dblAvailQty, "color:Red;", "") & "' " _
                    & " TabIndex='" & (10 + intSzLoop) & "'/>")
                Response.Write("</td>")

                Response.Write("</tr>")
                AddShipTo2DataTable(dtPOSzDtl.Rows(intSzLoop).Item("ShipToID"), dtPOSzDtl.Rows(intSzLoop).Item("ShipToDescr"), dtPOSzDtl.Rows(intSzLoop).Item("ShipToSeq"), IIf(dblAvailQty > 0, 1, 0))
            Next
            ' ------------------------------------------------------------------
            Response.Write("</table>")

        End Sub
        Private Sub DisplayPOItemShipToSizeDetails(ByVal strActID As String, ByVal strPOItemHdrRowID As String, ByVal strPOItemDtlRowID As String, ByVal strQRPODtlRowID As String, ByVal strSzGrpID As String, ByVal intAutoFillAcceptedQty As Integer, ByVal intRow As Integer)
            Dim intShpLoop, intSzLoop, intSr As Integer
            Dim strSql, strShipToID As String
            Dim dtPOSzDtl, dtSz As DataTable
            Dim dblOrderQty, dblInspectedQty, dblAvailQty, dblAcceptQty, dblRowAvailQty As Double

            ' -- Load Data -----------------------------------------------------
            strSql = " Select POShpSz.ShipToID, gdShp.ShipToSeq, ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End), " & _
                " POSz.ItemSizeID as SizeID, gdSz.SizeGroupDescr,  POShpSz.OrderQty * POItemDtl.QtySet As OrderQty, " & _
                " ISNULL((Select SUM(Case When QRHdr.Status in ('00','10') Then POHShpSz.OrderQty " & _
                " 			When QRHdr.Status in ('40','45','50') Then QRShpSz.AcceptedQty " & _
                " 			Else QRShpSz.AvailableQty End) As EarlierInspected " & _
                " 	From QRPOItemShipToSizeDtl QRShpSz " & _
                " 	Inner Join QRPOItemDtl QRDtl on QRDtl.pRowID = QRShpSz.QRPOItemDtlID " & _
                " 	Inner Join QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID And QRHdr.ActivityID = '" & strActID & "' " & _
                "                   And QRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	Inner Join POItemDtl PODtl on PODtl.pRowID = QRDtl.POItemDtlRowID " & _
                " 	Inner Join POItemHdrShipToSizeDtl POHShpSz on POHShpSz.POItemHdrID = PODtl.POItemHdrID And POHShpSz.ShipToID = QRShpSz.ShipToID And POHShpSz.SizeID = QRShpSz.SizeID " & _
                " 	Where QRDtl.POItemDtlRowID = POItemDtl.pRowID And QRDtl.pRowID <> '" & strQRPODtlRowID & "' " & _
                " 		And QRShpSz.ShipToID = POShpSz.ShipToID And QRShpSz.SizeID = POShpSz.SizeID),0) As EarlierInspected, " & _
                " 0 As AvailableQty, 0 as AcceptedQty " & _
                " From POItemHdrShipToSizeDtl POShpSz " & _
                " Inner Join POItemDtl POItemDtl On POItemDtl.pRowID = '" & strPOItemDtlRowID & "' And POItemDtl.POItemHdrID = POShpSz.POItemHdrID " & _
                " Inner Join POItemDtlSizeDtl POSz On POSz.POItemHdrID = POShpSz.POItemHdrID And POSz.POItemDtlID = POItemDtl.pRowID And POSz.SetSizeID = POShpSz.SizeID " & _
                " Inner Join AssoAddress gdShp On gdShp.pRowID = POShpSz.ShipToID " & _
                " Inner Join GenSizeGroupMst gdSz On gdSz.pRowID = POSz.ItemSizeID " & _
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
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' rowspan='2' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", 0)'>x</a>")
            Response.Write("</td>")
            Response.Write("<td width='19%' rowspan='2' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Ship To</td>")
            For intSzLoop = 0 To dtSz.Rows.Count - 1
                Response.Write("<td width='4%' colspan='4' nowrap valign='middle' align='center' class='silver bold XXSmall " & IIf(intSzLoop < dtSz.Rows.Count - 1, "BorderRightWhite", "") & "'>")
                Response.Write("" & Trim(dtSz.Rows(intSzLoop).Item("SizeGroupDescr")) & "</td>")
            Next
            Response.Write("</tr>")

            Response.Write("<tr>")
            For intSzLoop = 0 To dtSz.Rows.Count - 1
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderTopWhite BorderRightWhite'>Order<br />Quantity</td>")
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderTopWhite BorderRightWhite'>Inspected<br />Till Date</td>")
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderTopWhite BorderRightWhite'>Available<br />Quantity</td>")
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderTopWhite " & IIf(intSzLoop < dtSz.Rows.Count - 1, "BorderRightWhite", "") & "'>Accepted<br />Quantity</td>")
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
                Response.Write("<td align='right' valign='top' nowrap class='BorderLeft BorderRight BorderBottom questions XXSmall yellow'>")
                Response.Write("&nbsp;" & intSr & ".&nbsp;")
                Response.Write("&nbsp;</td>")

                ' Ship To Descr
                Response.Write("<td align='left' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall yellow'>" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToDescr")) & "</td>")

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
                    dblRowAvailQty += dblAvailQty

                    ' Order Qty
                    Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall yellow'>")
                    Response.Write("<input id='txtSzOrderQty" & strPOItemDtlRowID & "' name='txtSzOrderQty" & strPOItemDtlRowID & "' type='text' value='" & Format(dblOrderQty, "##0") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                    Response.Write("<input id='hdSzSizeID" & strPOItemDtlRowID & "' name='hdSzSizeID" & strPOItemDtlRowID & "' type='hidden' value='" & dtSz.Rows(intSzLoop).Item("SizeID") & "' />")
                    Response.Write("<input id='hdSzShipToID" & strPOItemDtlRowID & "' name='hdSzShipToID" & strPOItemDtlRowID & "' type='hidden' value='" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) & "' />")
                    Response.Write("</td>")

                    ' Inspected Earlier
                    Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall yellow'>")
                    Response.Write("<input id='txtSzInspEarlier" & strPOItemDtlRowID & "' name='txtSzInspEarlier" & strPOItemDtlRowID & "' type='text' value='" & Format(dblInspectedQty, "##0") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                    Response.Write("</td>")

                    ' Available  Qty
                    Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                    Response.Write("<input type='text' id='txtSzAvailableQty" & strPOItemDtlRowID & "' name='txtSzAvailableQty" & strPOItemDtlRowID & "' " _
                        & " value='" & Format(dblAvailQty, "##0") & "' " _
                        & " " & IIf(intMode > 0, " ", " readonly ") & " " _
                        & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & (intShpLoop + intSzLoop) & ", " & intRow & ", 0)' " _
                        & " class='InputNoBorder XXSmall questions' style='width:100%; text-align:Right; " _
                        & " " & IIf(dblAvailQty > dblOrderQty - dblInspectedQty, "color:Red;", "") & "' " _
                        & " TabIndex='" & (10 + intShpLoop) & "'/>")
                    Response.Write("</td>")

                    ' Accepted  Qty
                    Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                    Response.Write("<input type='text' id='txtSzAcceptedQty" & strPOItemDtlRowID & "' name='txtSzAcceptedQty" & strPOItemDtlRowID & "' " _
                        & " value='" & Format(IIf(intAutoFillAcceptedQty = 0, dblAcceptQty, dblAvailQty), "##0") & "' " _
                        & " " & IIf(intMode > 0 And intAutoFillAcceptedQty = 0, "", " readonly ") & " " _
                        & " onchange='CheckSizeQty(" & Chr(34) & strPOItemDtlRowID & Chr(34) & ", " & (intShpLoop + intSzLoop) & ", " & intRow & ", 1)' " _
                        & " class='InputNoBorder XXSmall questions' style='width:100%; text-align:Right; " _
                        & " " & IIf(intAutoFillAcceptedQty = 0 And dblAvailQty > dblAvailQty, "color:Red;", "") & "' " _
                        & " TabIndex='" & (10 + intShpLoop) & "'/>")
                    Response.Write("</td>")
                Next
                Response.Write("</tr>")
                AddShipTo2DataTable(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID"), dtPOSzDtl.Rows(intShpLoop).Item("ShipToDescr"), dtPOSzDtl.Rows(intShpLoop).Item("ShipToSeq"), IIf(dblRowAvailQty > 0, 1, 0))

                Do While intShpLoop < dtPOSzDtl.Rows.Count
                    If strShipToID <> Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) Then Exit Do
                    intShpLoop += 1
                Loop

            End While
            ' ------------------------------------------------------------------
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
            strValue = "ShowHideID(GetObjectByID(" & Chr(34) & "btnQRInspectionComments_AddComments" & Chr(34) & "), ##SHOW##)"
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'  onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")

            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' colspan='4' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='QRComments' class='questions Bold SmallCaps' href='#Top'>&nbsp;Comments</a>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver'>&nbsp;")
            Response.Write("<input type='hidden' id='hdQRInspectionComments_Save' name='hdQRInspectionComments_Save' value='' />")
            If intMode > 0 Then
                Response.Write("<input id='btnQRInspectionComments_AddComments' name='btnQRInspectionComments_AddComments' class='InputTopButton AncHomePage' type='button' " _
                    & " style='visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & "' " _
                    & " value='Add' onclick=javascript:QRInspectionComments_AddComments(2) />")
            End If
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver'>&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver' colspan='6'>")
            Response.Write("<table id='QRInspectionComments_Table' name='QRInspectionComments_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
            ' ========= End - Inspection Report Comments =====================================================        
        End Sub
#End Region

        Public Sub DisplayVendorAcceptance()
            Dim strShowNoShowValue As String

            If intVendorAcceptance < 1 Then
                Response.Write("&nbsp;")
                Exit Sub
            End If

            strShowNoShowValue = "name='exHdrVendorAcceptance' id='exHdrVendorAcceptance' style='display: " & IIf(FrontObject.GetFormConfig(dtFormConfig, "VendorAcceptance") = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write(" <tr " & strShowNoShowValue & " height='24'>")
            Response.Write("    <td width='98%' nowrap align='left' colspan = '3' class='BorderLeft BorderRight BorderBottom BorderTop Bold' valign='middle'>&nbsp;Vendor Acceptance&nbsp;</td> ")
            Response.Write("    <td width='2%' nowrap align='right' onclick='javascript:CloseTree(" & Chr(34) & "VendorAcceptance" & Chr(34) & ")' " & _
                                        " valign='middle' style='cursor: pointer' class='BorderRight BorderBottom BorderTop XXSmall Bold questext2'>&nbsp;x&nbsp;</td>")
            Response.Write(" </tr>")
            Response.Write(" <tr " & strShowNoShowValue & " height='24'>")
            Response.Write("    <td width='2%' nowrap class='BorderLeft BorderRight BorderBottom' valign='middle'>&nbsp;Intimation Send On:&nbsp;</td>")
            Response.Write("    <td nowrap width='48%' class='BorderRight BorderBottom questext2'>&nbsp; ")
            If CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorAcceptanceIntimation"), intDtFormat) = "" Then
                Response.Write("    <img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "'/>&nbsp;")
            Else
                Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorAcceptanceIntimation"), intDtFormat))
            End If
            Response.Write("    </td> ")
            Response.Write("    <td width='2%' nowrap class='BorderLeft BorderRight BorderBottom' valign='middle'>&nbsp;Acceptance On:&nbsp;</td> ")
            Response.Write("    <td nowrap width='48%' class='BorderRight BorderBottom questext2'>&nbsp;  ")
            If CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorAcceptanceOn"), intDtFormat) <> "" Then
                Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorAcceptanceOn"), intDtFormat))
            End If
            Response.Write("    </td> ")
            Response.Write(" </tr>")

            If Trim(dtHdr.Rows(0).Item("VendorAcceptanceComment")) <> "" Then
                Response.Write(" <tr " & strShowNoShowValue & " height='24'>")
                Response.Write("    <td width='100%' align='left' colspan = '4' class='BorderLeft BorderRight' valign='middle'>&nbsp;Comment:&nbsp;</td>")
                Response.Write(" </tr>")
                Response.Write(" <tr " & strShowNoShowValue & " height='24'>")
                Response.Write("    <td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderRight'>&nbsp;</td>")
                Response.Write("    <td colspan='3' align='left' class='BorderRight questext2'>")
                Response.Write("        <textarea id='VendorAcceptanceComment' name='VendorAcceptanceComment' class='InputBorder questext2' style='width:100%' rows='4' cols='50' readOnly>" & Trim(dtHdr.Rows(0).Item("VendorAcceptanceComment")) & "</textarea>")
                Response.Write("    </td>")
                Response.Write(" </tr>")
            End If

            If CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorAcceptanceOn"), intDtFormat) = "" Then
                Response.Write(" <tr " & strShowNoShowValue & " height='24'>")
                Response.Write("    <td width='100%' align='center' colspan = '4' class='BorderLeft BorderRight BorderBottom' valign='middle'>&nbsp;")
                Response.Write("      <input type='button' name='btnVenderAccept' id='btnVenderAccept' value='" & " Send Intimation " & IIf(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorAcceptanceIntimation"), intDtFormat) <> "", "Again ", "") & "' " _
                                            & " onclick = 'javascript:OpenIntimationDetails();' class='InputButtonBorder XXSmall' style='width:150px; height: 20px; margin-left: 4px;'  " & IIf(intMode > 0, "", " disable ") & " />")
                Response.Write("    &nbsp;</td>")
                Response.Write(" </tr>")
            ElseIf Trim(dtHdr.Rows(0).Item("VendorAcceptanceHostAddress")) <> "" Then
                Response.Write(" <tr " & strShowNoShowValue & " height='24'>")
                Response.Write("    <td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderRight'>&nbsp;IP Address&nbsp;</td>")
                Response.Write("    <td colspan='3' align='left' class='BorderRight questext2'>" & Trim(dtHdr.Rows(0).Item("VendorAcceptanceHostAddress")) & "&nbsp;</td>")
                Response.Write(" </tr>")
            End If
            Response.Write("</table>")


        End Sub
        Private Sub BuildDocMenu()
            mnuDocPrint.DisplayVisible = Trim(strpRowID) <> ""
            If Not mnuDocPrint.DisplayVisible Then Exit Sub
            Dim strSql, strWhere As String

            ' --- Build Where Clause ------------------------
            strWhere = ""
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) > 0 Then strWhere = " And opt.OpenMode > 1 "
            ' -----------------------------------------------

            ' --- Load Doc List -----------------------------
            strSql = "Select 1 As id, Convert(int, null) As Parent_ID, " & _
                " Convert(varchar(255), ' Print') As Title, Convert(varchar(255), '') As URL, Convert(varchar(255), '..\sysImages\Print.jpg') As Image, 0 As Sequence " & _
                " Where 1=1 " & _
                "           UNION               " & _
                " Select Convert(int, Substring(opt.OptionID,7,3)) As id, 1 As Parent_ID, " & _
                " Title = (Case lTrim(rTrim(opt.MoreDetails)) When '' Then lTrim(rTrim(opt.OptionName)) Else lTrim(rTrim(opt.MoreDetails)) End), " & _
                " 'javascript:PrintDOC('''+opt.Param+''','+Str(opt.OpenMode,1)+',''INSP'')' As URL, " & _
                " Convert(varchar(255), '') As Image, Convert(int, Substring(opt.OptionID,7,3)) As Sequence " & _
                " From OptionTable opt " & _
                " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' And ur.OptionID = opt.OptionID " & _
                " Where opt.ParentID Like '900084000' And opt.Applicability = 'F' " & strWhere & " "

            If blnUserSelection Then
                strSql &= "           UNION               " & _
                " SELECT 98 As id, 1 As Parent_ID, 'Inspection Details Report' Title, 'javascript:PrintDOC(''INSPXREP_JnJ'',0,''INSPX'')' As URL,  " & _
                " Convert(varchar(255), '') As Image, 98 As Sequence  " & _
                "           UNION               " & _
                " SELECT 99 As id, 1 As Parent_ID, 'Inspection Details(PDF)' Title, 'javascript:PrintDOC(''INSPXREP_JnJ'',1,''INSPX'')' As URL,  " & _
                " Convert(varchar(255), '') As Image, 99 As Sequence  " & _
                " Order by ID "
            End If
            DataSet = CommonFxn.GetData(strSql)
            ' -----------------------------------------------

            ' --- Reload If Single Option -------------------
            If DataSet.Tables(0).Rows.Count = IIf(blnUserSelection, 4, 2) Then
                strSql = "Select Convert(int, Substring(opt.OptionID,7,3)) As id, Convert(int, null) As Parent_ID, " & _
                    " Title = (Case lTrim(rTrim(opt.MoreDetails)) When '' Then lTrim(rTrim(opt.OptionName)) Else lTrim(rTrim(opt.MoreDetails)) End), " & _
                    " 'javascript:PrintDOC('''+opt.Param+''','+Str(opt.OpenMode,1)+',''INSP'')' As URL, " & _
                    " Convert(varchar(255), '..\sysImages\Print.jpg') As Image, 0 As Sequence " & _
                    " From OptionTable opt " & _
                    " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' And ur.OptionID = opt.OptionID " & _
                    " Where opt.ParentID Like '900084000' And opt.Applicability = 'F' " & strWhere & " " & _
                    " Order by ID "
                DataSet = CommonFxn.GetData(strSql)
            End If

            ' -----------------------------------------------

            ' --- Clear Menu --------------------------------
            mnuDocPrint.Items.Clear()
            ' -----------------------------------------------
            Dim c1MenuItem As New C1.Web.UI.Controls.C1Menu.C1MenuItem
            ' --- Build Menu ---------------------------------

            ' --- Update -------------------------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Update", "javascript:callSubmit()", "../sysImages/icon_Save.gif")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Rework -------------------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", "../sysImages/undo.gif")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Delete -------------------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", "../sysImages/cross.gif")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Approve ------------------------------------
            If btnQAApproval.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " " & IIf(Not IsDBNull(dtHdr.Rows(0).Item("recApproveDt")), "Dis Approve", "Approve"), _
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
        Private Sub BuildDocMenuV1()
            mnuDocPrint.DisplayVisible = Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1
            If Not mnuDocPrint.DisplayVisible Then Exit Sub
            Dim c1MenuItem As New C1.Web.UI.Controls.C1Menu.C1MenuItem
            ' --- Build Menu ---------------------------------
            mnuDocPrint.Items.Clear()
            ' --- Update -------------------------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Update", "javascript:callSubmit()", "../sysImages/icon_Save.gif")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Rework -------------------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Delete -------------------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Approve ------------------------------------
            If btnQAApproval.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, IIf(Not IsDBNull(dtHdr.Rows(0).Item("recApproveDt")), "Dis Approve", "Approve"), "javascript:ClickServerSizeButton(" & Chr(34) & btnQAApproval.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Print --------------------------------------
            c1MenuItem = FrontObject.CreateC1MenuItem(0, "Print", DBNull.Value.ToString)
            mnuDocPrint.Items.Add(c1MenuItem)
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101, "Blank Format (Excel)", "javascript:OpenInspectionreport('Excel', 'XLS_BLANK','" & strpRowID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 2, "Inspection Report - Format 1", "javascript:OpenInspectionreport('Inspection','INSPREP','" & strpRowID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 4, "Inspection Report - Format 2", "javascript:OpenInspectionreport('Inspection','INSPREP_JnJ1','" & strpRowID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 5, "Inspection Report - Format 3", "javascript:OpenInspectionreport('Inspection','INSPREP_KRIMSON','" & strpRowID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 6, "Inspection Report - Format 4", "javascript:OpenInspectionreport('Inspection','INSPREP_JnJ2','" & strpRowID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 7, "Inspection Report (Excel)", "javascript:OpenInspectionreport('Excel', 'XLS_INSPREP','" & strpRowID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 8, "Measurement Chart (Excel)", "javascript:OpenInspectionreport('Excel', 'XLS_INSPMEASUREMENT','" & strpRowID & "')")
            '-----------------------------------------------
        End Sub

#End Region

#Region " Client side Functions - called via AJAX "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetQRSampleSizeAndDefects(ByVal strInspLvlID As String, ByVal dblBatchSize As Double, ByVal strQLMajorID As String, ByVal strQLMinorID As String) As String
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            GetQRSampleSizeAndDefects = POFxn.GetQRSampleSizeAndDefects(strInspLvlID, dblBatchSize, strQLMajorID, strQLMinorID)
        End Function
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick    '', btnApprove.ServerClick
            Dim blnHdrDirty, blnItemDirty, blnCommentsDirty As Boolean

            ' -- Get Form Values into Datatable -----------------------------------
            blnHdrDirty = GetQRHeader()
            blnItemDirty = GetQRItemDetails()
            blnCommentsDirty = GetQRComments()
            ' ---------------------------------------------------------------------

            ' -- Server side Validation -------------------------------------------
            '       - None -
            ' ---------------------------------------------------------------------

            ' -- Save Datatables to Database --------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If blnHdrDirty Then
                If strpRowID = "" Then
                    'Generate strpRowID
                    strpRowID = CommonFxn.GenerateNewID("QRFeedbackHdr")
                    strQry = " Insert into QRFeedbackHdr (pRowID, LocID, DefectListType, InspectionDt, " & _
                        " ActivityID, CustomerID, VendorID, VendorAddress, VendorContact, QRID, InspectorID, " & _
                        " InspectionLevel, QLMajor, QLMinor, TypeofInspection, InspectionPlan, SamplingPlan InspectionMode, AQLFormula, AutoFillQty, AutoFillAcceptedQty, AutoFillCarton, " & _
                        " Status,POQAStatusID, recAddUser, recEnable, recDirty, recUser) " & _
                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " " & Val(dtHdr.Rows(0).Item("DefectListType")) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("ActivityID") = "", "Null", "'" & dtHdr.Rows(0).Item("ActivityID") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("CustomerID") = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("VendorID") = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("VendorAddressID") = "", "Null", "'" & dtHdr.Rows(0).Item("VendorAddressID") & "'") & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "''") & "', " & _
                        " " & IIf(dtHdr.Rows(0).Item("QRID") = "", "Null", "'" & dtHdr.Rows(0).Item("QRID") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("InspectorID") = "", "Null", "'" & dtHdr.Rows(0).Item("InspectorID") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("InspectionLevelID") = "", "", "'" & dtHdr.Rows(0).Item("InspectionLevelID") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("QLMajorID") = "", "Null", "'" & dtHdr.Rows(0).Item("QLMajorID") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("QLMinorID") = "", "Null", "'" & dtHdr.Rows(0).Item("QLMinorID") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("TypeofInspection") = "", "", "'" & dtHdr.Rows(0).Item("TypeofInspection") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("InspectionPlan") = "", "Null", "'" & dtHdr.Rows(0).Item("InspectionPlan") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("SamplingPlan") = "", "Null", "'" & dtHdr.Rows(0).Item("SamplingPlan") & "'") & ", " & _
                        " " & dtHdr.Rows(0).Item("InspectionMode") & ", " & _
                        " " & dtHdr.Rows(0).Item("AQLFormula") & ", " & _
                        " " & dtHdr.Rows(0).Item("AutoFillQty") & ", " & _
                        " " & dtHdr.Rows(0).Item("AutoFillAcceptedQty") & ", " & _
                        " " & dtHdr.Rows(0).Item("AutoFillCarton") & ", " & _
                        " '00', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("POQAStatusID")) = "", "Null", "'" & dtHdr.Rows(0).Item("POQAStatusID") & "'") & ", " & _
                        " '" & CommonFxn.User.ID & "', 1, 1, '" & CommonFxn.User.ID & "' ) "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "QRFeedbackHdr") < 0 Then
                        ErrorCode2Msg("Could not Insert Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                Else
                    strQry = " Update QRFeedbackHdr set " & _
                        " InspectionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat), intDtFormat) & ", " & _
                        " ActivityID = " & IIf(Trim(dtHdr.Rows(0).Item("ActivityID")) = "", "Null", "'" & dtHdr.Rows(0).Item("ActivityID") & "'") & ", " & _
                        " VendorAddress = " & IIf(Trim(dtHdr.Rows(0).Item("VendorAddressID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorAddressID") & "'") & ", " & _
                        " VendorContact = '" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "''") & "', " & _
                        " InspectorID = " & IIf(Trim(dtHdr.Rows(0).Item("InspectorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("InspectorID") & "'") & ", " & _
                        " InspectionLevel = " & IIf(Trim(dtHdr.Rows(0).Item("InspectionLevelID")) = "", "Null", "'" & dtHdr.Rows(0).Item("InspectionLevelID") & "'") & ", " & _
                        " QLMajor = " & IIf(Trim(dtHdr.Rows(0).Item("QLMajorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QLMajorID") & "'") & ", " & _
                        " QLMinor = " & IIf(Trim(dtHdr.Rows(0).Item("QLMinorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QLMinorID") & "'") & ", " & _
                        " TypeofInspection = " & IIf(Trim(dtHdr.Rows(0).Item("TypeofInspection")) = "", "Null", "'" & dtHdr.Rows(0).Item("TypeofInspection") & "'") & ", " & _
                        " InspectionPlan = " & IIf(Trim(dtHdr.Rows(0).Item("InspectionPlan")) = "", "Null", "'" & dtHdr.Rows(0).Item("InspectionPlan") & "'") & ", " & _
                        " SamplingPlan = " & IIf(Trim(dtHdr.Rows(0).Item("SamplingPlan")) = "", "Null", "'" & dtHdr.Rows(0).Item("SamplingPlan") & "'") & ", " & _
                        " AQLFormula = " & dtHdr.Rows(0).Item("AQLFormula") & ", " & _
                        " AutoFillQty = " & dtHdr.Rows(0).Item("AutoFillQty") & ", " & _
                        " AutoFillAcceptedQty = " & dtHdr.Rows(0).Item("AutoFillAcceptedQty") & ", " & _
                        " AutoFillCarton = " & dtHdr.Rows(0).Item("AutoFillCarton") & ", " & _
                        " Status = '" & dtHdr.Rows(0).Item("Status") & "', " & _
                        " SampleCodeID = " & IIf(dtHdr.Rows(0).Item("SampleCodeID") = "", "Null", "'" & dtHdr.Rows(0).Item("SampleCodeID") & "'") & ", " & _
                        " AvailableQty = " & dtHdr.Rows(0).Item("AvailableQty") & ", AllowedInspectionQty = " & dtHdr.Rows(0).Item("AllowedInspectionQty") & ", " & _
                        " InspectedQty = " & dtHdr.Rows(0).Item("InspectedQty") & ", AcceptedQty = " & dtHdr.Rows(0).Item("AcceptedQty") & ", " & _
                        " CartonsPacked = " & dtHdr.Rows(0).Item("CartonsPacked") & ", AllowedCartonInspection = " & dtHdr.Rows(0).Item("AllowedCartonInspection") & ", " & _
                        " CartonsInspected = " & dtHdr.Rows(0).Item("CartonsInspected") & ", " & _
                        " CritialDefectsAllowed = " & dtHdr.Rows(0).Item("CritialDefectsAllowed") & ", " & _
                        " MajorDefectsAllowed = " & dtHdr.Rows(0).Item("MajorDefectsAllowed") & ", " & _
                        " MinorDefectsAllowed = " & dtHdr.Rows(0).Item("MinorDefectsAllowed") & ", " & _
                        " POQAStatusID = " & IIf(Trim(dtHdr.Rows(0).Item("POQAStatusID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("POQAStatusID")) & "'") & ", " & _
                        " POQAStatusChangeID= " & IIf(Trim(dtHdr.Rows(0).Item("POQAStatusChangeID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("POQAStatusChangeID")) & "'") & ", " & _
                        " POQAStatusChangeDescr= '" & Replace(Trim(dtHdr.Rows(0).Item("POQAStatusChangeDescr")), "'", "''") & "', " & _
                        " recDirty=1, recEnable=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "QRFeedbackHdr") < 0 Then
                        ErrorCode2Msg("Could not Update Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                End If
            End If
            'To maintain Status Log-----------------------------------
            If dtHdr.Rows(0).Item("POStatusDirty") = 1 Then
                If Not SaveStatusChange() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            If blnItemDirty Then
                If Not SaveQRItemDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

            If blnHdrDirty Then
                If Not SaveQRItemDetailsUpdatePOTnATarget() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

            If Not POFxn.AddQRItemDetails(strpRowID, Trim(Request("hdAddPOItemID")), dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("VendorID"), intInspectionMode) Then
                ErrorCode2Msg("Could not insert PO Items!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            If blnCommentsDirty Then
                If Not SaveQRComments() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

            blnSendEmail = False
            If intVendorAcceptance > 0 AndAlso "--40--50--60--62--65--".IndexOf(dtHdr.Rows(0).Item("Status")) > 0 Then
                blnSendEmail = True
            End If

            UpdatePOTnA(Trim(dtHdr.Rows(0).Item("Status")), Trim(dtHdr.Rows(0).Item("Status")) <> strQRStatus)
            ' ------------------------------Save Item Details  ------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            ErrorCode2Msg("")
            blnRefresh = True
            LoadDataTables()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Get Header Data "
        Private Function GetQRHeader() As Boolean
            Dim blnDirty, blnPOStatusDirty As Boolean
            Dim TempArr(2) As String

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerID", Request("hdCustomerID"), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Request("hdVendorID"), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorAddressID", cboVendorAddress.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorContact", Trim(Request("txtVenContact")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QRID", cboQRID.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectorID", cboInspectorId.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Inspector", cboInspectorId.SelectedItem.Text, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectionDt", Request("txtInspectionDate"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ActivityID", cboActivity.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectionLevelID", cboInspectionLvl.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QLMajorID", cboQLMajor.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QLMinorID", cboQLMinor.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TypeofInspection", cboTypeInspection.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectionPlan", cboInspectionPlan.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SamplingPlan", cboSamplePlan.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Status", cboStatus.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AQLFormula", Val(Request("hdAQLFormula")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AutoFillQty", Val(Request("chkAutoFillQty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AutoFillAcceptedQty", Val(Request("chkAutoFillAcceptedQty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AutoFillCarton", Val(Request("chkAutoFillCarton")), blnDirty)
            blnPOStatusDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POQAStatusID", cboPOQAStatus.SelectedValue, blnPOStatusDirty)
            ' blnPOStatusDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POQAStatusDs", cboPOQAStatus.SelectedItem.Text, blnPOStatusDirty)

            If blnPOStatusDirty And Trim(Request("hdChangeReason")) <> "" Then
                TempArr = Split(Trim(Request("hdChangeReason")), "|")
                If TempArr.Length < 2 Then ReDim Preserve TempArr(1)
                dtHdr.Rows(0).Item("POQAStatusChangeID") = TempArr(0)
                dtHdr.Rows(0).Item("POQAStatusChangeDs") = TempArr(1)
                dtHdr.Rows(0).Item("POQAStatusChangeDescr") = TempArr(1)
                dtHdr.Rows(0).Item("POStatusDirty") = 1 : blnDirty = True
            End If

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SampleCodeID", Trim(Request("hdSampleCodeID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SampleSizeDescr", Trim(Request("txtSampleSizeCodeDescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AvailableQty", Val(Request("txtTotalAvailableQty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AllowedInspectionQty", Val(Request("txtSampleSizeCodeQty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectedQty", Val(Request("txtTotalInspectedQty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AcceptedQty", Val(Request("txtTotalAcceptedQty")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CartonsPacked", Val(Request("txtTotalCartonsPacked")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AllowedCartonInspection", Val(Request("txtTotalToInspectCartons")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CartonsInspected", Val(Request("txtTotalInspectedCartons")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CriticalDefect", Val(Request("txtTotalCritical")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MajorDefect", Val(Request("txtTotalMajor")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MinorDefect", Val(Request("txtTotalMinor")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CritialDefectsAllowed", Val(Request("txtCriticalDefectsAllowed")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MajorDefectsAllowed", Val(Request("txtMajorDefectsAllowed")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MinorDefectsAllowed", Val(Request("txtMinorDefectsAllowed")), blnDirty)

            GetQRHeader = blnDirty
        End Function
        Private Function SaveStatusChange() As Boolean
            Dim strPOQAStatusChangeDs, strLogRowID As String

            If Trim(dtHdr.Rows(0).Item("POQAStatusChangeID")) = "" Then
                strPOQAStatusChangeDs = Trim(dtHdr.Rows(0).Item("POQAStatusChangeDescr"))
            Else
                strPOQAStatusChangeDs = FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(dtHdr.Rows(0).Item("POQAStatusChangeID")) & "'", "MainDescr")
            End If

            strLogRowID = CommonFxn.GenerateNewID("POQAStatusHistory")
            strQry = " Insert into POQAStatusHistory (pRowID, LocID, InspectionID, StatusDs, ReasonDs, " & _
                " Type, recDirty, recEnable, recUser, recAddDt, recDt ) " & _
                " values ('" & strLogRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strpRowID & "', " & _
                " '" & Replace(Trim(cboPOQAStatus.SelectedItem.Text), "'", "''") & "', " & _
                " '" & Replace(Trim(strPOQAStatusChangeDs), "'", "''") & "', " & _
                " '21', 1, 1, '" & CommonFxn.User.ID & "', getDate(), getdate())"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Return True
        End Function
#End Region

#Region " Save PO Items "
        Private Function SaveQRItemDetails() As Boolean
            Dim intLoop As Integer
            Dim strQry As String

            For intLoop = 0 To dtItemHdr.Rows.Count - 1
                If Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) <> "" And dtItemHdr.Rows(intLoop).Item("recDirty") = 1 Then
                    If dtItemHdr.Rows(intLoop).Item("RemoveFlag") = 1 Then      ' Delete

                        ' QR PO Item Ship to - Size Detail
                        strQry = " Delete QRPOItemShipToSizeDtl " & _
                            " Where QRPOItemDtlID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry, strpRowID & "|" & dtItemHdr.Rows(intLoop).Item("pRowID"), "QR Item Updation", "QRPOItemDtl") < 0 Then
                            ErrorCode2Msg("Could not update Item - Ship To & Size - details")
                            Return False
                        End If

                        ' QR PO Item Size Detail
                        strQry = " Delete QRPOItemSizeDtl " & _
                            " Where QRPOItemDtlID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry, strpRowID & "|" & dtItemHdr.Rows(intLoop).Item("pRowID"), "QR Item Updation", "QRPOItemDtl") < 0 Then
                            ErrorCode2Msg("Could not update Item - Size - details")
                            Return False
                        End If

                        ' QR PO Item Ship to Detail
                        strQry = " Delete QRPOItemShipToDtl " & _
                            " Where QRPOItemDtlID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry, strpRowID & "|" & dtItemHdr.Rows(intLoop).Item("pRowID"), "QR Item Updation", "QRPOItemDtl") < 0 Then
                            ErrorCode2Msg("Could not update Item - Ship To - details")
                            Return False
                        End If

                        ' Audit Worksheet - Peice Wise
                        strQry = " Delete QRAuditWorksheetDetails " & _
                            " Where QRPOItemDtlRowID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Item Audit Worksheet details")
                            Return False
                        End If

                        ' Audit Worksheet - Batch Wise
                        strQry = " Delete QRAuditBatchDetails " & _
                            " Where QRPOItemDtlRowID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Item Audit Worksheet details")
                            Return False
                        End If

                        ' QR PO Item Detail
                        strQry = " Delete QRPOItemDtl " & _
                            " Where pRowID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry, strpRowID & "|" & dtItemHdr.Rows(intLoop).Item("pRowID"), "QR Item Updation", "QRPOItemDtl") < 0 Then
                            ErrorCode2Msg("Could not update Item details")
                            Return False
                        End If
                    Else                                                        ' Update
                        strQry = " Update QRPOItemDtl Set " & _
                            " POTnARowID = " & IIf(Trim(dtItemHdr.Rows(intLoop).Item("POTnARowID")) = "", "Null", "'" & dtItemHdr.Rows(intLoop).Item("POTnARowID") & "'") & ", " & _
                            " AvailableQty = " & dtItemHdr.Rows(intLoop).Item("AvailableQty") & ", " & _
                            " AllowedInspectionQty = " & dtItemHdr.Rows(intLoop).Item("AllowedInspectionQty") & ", " & _
                            " InspectedQty = " & dtItemHdr.Rows(intLoop).Item("InspectedQty") & ", " & _
                            " AcceptedQty = " & dtItemHdr.Rows(intLoop).Item("AcceptedQty") & ", " & _
                            " FurtherInspectionReqd = " & dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") & ", " & _
                            " CartonsPacked = " & dtItemHdr.Rows(intLoop).Item("CartonsPacked") & ", " & _
                            " AllowedCartonInspection = " & dtItemHdr.Rows(intLoop).Item("AllowedCartonInspection") & ", " & _
                            " CartonsInspected = " & dtItemHdr.Rows(intLoop).Item("CartonsInspected") & ", " & _
                            " SampleCodeID = " & IIf(Trim(dtItemHdr.Rows(intLoop).Item("SampleCodeID")) = "", "null", "'" & Trim(dtItemHdr.Rows(intLoop).Item("SampleCodeID")) & "'") & ", " & _
                            " CriticalDefectsAllowed = " & dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed") & ", " & _
                            " MajorDefectsAllowed = " & dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed") & ", " & _
                            " MinorDefectsAllowed = " & dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed") & ", " & _
                            " recEnable=1,recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'"

                        If CommonFxn.ExecuteQuery(strQry, strpRowID & "|" & dtItemHdr.Rows(intLoop).Item("pRowID"), "QR Item Updation", "QRPOItemDtl") < 0 Then
                            ErrorCode2Msg("Could not update Item details")
                            Return False
                        End If


                        If dtItemHdr.Rows(intLoop).Item("SizeBreakUP") > 0 And dtItemHdr.Rows(intLoop).Item("ShipToBreakUP") > 0 Then
                            If Not SaveShipToSizeDetails(dtItemHdr.Rows(intLoop).Item("pRowID")) Then
                                ErrorCode2Msg("Could not Update Inspection Report Ship To & Size Break-up!!")
                                Return False
                            End If
                        ElseIf dtItemHdr.Rows(intLoop).Item("SizeBreakUP") > 0 And dtItemHdr.Rows(intLoop).Item("ShipToBreakUP") = 0 Then
                            If Not SaveSizeDetails(dtItemHdr.Rows(intLoop).Item("pRowID")) Then
                                ErrorCode2Msg("Could not Update Inspection Report Size Break-up!!")
                                Return False
                            End If
                        ElseIf dtItemHdr.Rows(intLoop).Item("SizeBreakUP") = 0 And dtItemHdr.Rows(intLoop).Item("ShipToBreakUP") > 0 Then
                            If Not SaveShipToDetails(dtItemHdr.Rows(intLoop).Item("pRowID")) Then
                                ErrorCode2Msg("Could not Update Inspection Report Ship To Break-up!!")
                                Return False
                            End If
                        End If

                        If blnUserSelection Then
                            If Not SaveQRPOItemDtl0(dtItemHdr.Rows(intLoop).Item("pRowID")) Then
                                ErrorCode2Msg("Could not Update Inspection Item Details!!")
                                Return False
                            End If
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function SaveQRItemDetailsUpdatePOTnATarget() As Boolean
            Dim intLoop, intUpdatePOTnA, intDaysDifference As Integer
            Dim strQry As String

            ' 0~Do not Update|1~Always revise target date as per inspection planned|2~Revise target date, if planned earlier|3~Revise target date, if planned late
            intUpdatePOTnA = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.UpdatePOTnATarget, FrontCommon.InspectionActivityGroup.None)
            If intUpdatePOTnA < 1 Then Return True

            For intLoop = 0 To dtItemHdr.Rows.Count - 1
                If Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) <> "" _
                        And dtItemHdr.Rows(intLoop).Item("recDirty") = 1 _
                        And InStr("--10--30--", Trim(dtHdr.Rows(0).Item("Status"))) > 0 Then

                    intDaysDifference = CommonFxn.DateCheck.GetDatesDifference(dtItemHdr.Rows(intLoop).Item("EstimatedDt"), dtHdr.Rows(0).Item("InspectionDt"))

                    If (intUpdatePOTnA = 1 And intDaysDifference <> 0) _
                                Or (intUpdatePOTnA = 2 And intDaysDifference < 0) _
                                Or (intUpdatePOTnA = 3 And intDaysDifference > 0) Then

                        ' Set Activity Target Date in PO TnA
                        strQry = " Update POTnA Set  " & _
                            " EstimatedDt=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat), intDtFormat) & ", " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtItemHdr.Rows(intLoop).Item("POTnARowID") & "' "
                        CommonFxn.ExecuteQuery(strQry)

                        If intDaysDifference > 0 Then   ' Extend / Recompute PO TnA END Date
                            strQry = " Update POItemDtl Set EndDt = ISNULL((Select Max(POTnA.EstimatedDt) as EndDt From POTnA " & _
                                "                                           INNER Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID AND ISNULL(gd.numVal6,0) < 1 " & _
                                "                                           WHERE POTnA.POItemDtlRowID = POItemDtl.pRowID),EndDate) " & _
                                " WHERE pRowID = '" & Trim(dtItemHdr.Rows(intLoop).Item("POItemDtlRowID")) & "' "
                            CommonFxn.ExecuteQuery(strQry)
                        End If
                    End If

                End If
            Next
            Return True
        End Function
        Private Function GetQRItemDetails() As Boolean
            Dim intLoop As Integer
            Dim arrQRItemRowID(), arrPOItemDtlRowID(), arrSizeBreakUP(), arrShipToBreakUP(), arrAvailableQty(), arrAllowedInspectionQty(), arrInspectedQty(), arrAcceptedQty(), _
                arrFurtherInspectionReqd(), arrCartonsPacked(), arrAllowedCartonInspection(), arrCartonsInspected(), _
                arrItemSampleSizeCodeDescr(), arrItemSampleCodeID(), arrItemCriticalDefectsAllowed(), arrItemMajorDefectsAllowed(), arrItemMinorDefectsAllowed() As String
            Dim dr() As DataRow

            ' -- Get Field Values to Update -------------------------------------------------------
            arrQRItemRowID = Request.Form.GetValues("hdItemRowID")
            arrPOItemDtlRowID = Request.Form.GetValues("hdPOItemDtlRowID")
            arrSizeBreakUP = Request.Form.GetValues("hdSizeBreakUP")
            arrShipToBreakUP = Request.Form.GetValues("hdShipToBreakUP")
            arrAvailableQty = Request.Form.GetValues("txtAvailableQty")
            arrAllowedInspectionQty = Request.Form.GetValues("txtToInspectQty")
            arrInspectedQty = Request.Form.GetValues("txtInspectedQty")
            arrAcceptedQty = Request.Form.GetValues("txtAcceptedQty")
            arrFurtherInspectionReqd = Request.Form.GetValues("hdFurtherInspectionReqd")
            arrCartonsPacked = Request.Form.GetValues("txtCartonsPacked")
            arrAllowedCartonInspection = Request.Form.GetValues("txtToInspectCartons")
            arrCartonsInspected = Request.Form.GetValues("txtCartonsInspected")

            arrItemSampleSizeCodeDescr = Request.Form.GetValues("txtItemSampleSizeCodeDescr")
            arrItemSampleCodeID = Request.Form.GetValues("hdItemSampleCodeID")
            arrItemCriticalDefectsAllowed = Request.Form.GetValues("hdItemCriticalDefectsAllowed")
            arrItemMajorDefectsAllowed = Request.Form.GetValues("hdItemMajorDefectsAllowed")
            arrItemMinorDefectsAllowed = Request.Form.GetValues("hdItemMinorDefectsAllowed")

            If Not IsNothing(arrQRItemRowID) Then
                For intLoop = 0 To arrQRItemRowID.Length - 1
                    dr = dtItemHdr.Select("pRowID = '" & arrQRItemRowID(intLoop) & "'")
                    If dr.Length > 0 Then
                        dr(0).Item("SizeBreakUP") = Val(arrSizeBreakUP(intLoop))
                        dr(0).Item("ShipToBreakUP") = Val(arrShipToBreakUP(intLoop))

                        dr(0).Item("AvailableQty") = Val(arrAvailableQty(intLoop))
                        dr(0).Item("AllowedInspectionQty") = Val(arrAllowedInspectionQty(intLoop))
                        dr(0).Item("InspectedQty") = Val(arrInspectedQty(intLoop))
                        dr(0).Item("AcceptedQty") = Val(arrAcceptedQty(intLoop))
                        dr(0).Item("FurtherInspectionReqd") = Val(arrFurtherInspectionReqd(intLoop))

                        If Not IsNothing(arrCartonsPacked) Then If arrCartonsPacked.Length > intLoop Then _
                            dr(0).Item("CartonsPacked") = Val(arrCartonsPacked(intLoop))
                        If Not IsNothing(arrAllowedCartonInspection) Then If arrAllowedCartonInspection.Length > intLoop Then _
                            dr(0).Item("AllowedCartonInspection") = Val(arrAllowedCartonInspection(intLoop))
                        If Not IsNothing(arrCartonsInspected) Then If arrCartonsInspected.Length > intLoop Then _
                            dr(0).Item("CartonsInspected") = Val(arrCartonsInspected(intLoop))

                        dr(0).Item("SampleSizeDescr") = Trim(arrItemSampleSizeCodeDescr(intLoop))
                        dr(0).Item("SampleCodeID") = Trim(arrItemSampleCodeID(intLoop))
                        If Not IsNothing(arrItemCriticalDefectsAllowed) Then If arrItemCriticalDefectsAllowed.Length > intLoop Then _
                            dr(0).Item("CriticalDefectsAllowed") = Val(arrItemCriticalDefectsAllowed(intLoop))
                        If Not IsNothing(arrItemMajorDefectsAllowed) Then If arrItemMajorDefectsAllowed.Length > intLoop Then _
                            dr(0).Item("MajorDefectsAllowed") = Val(arrItemMajorDefectsAllowed(intLoop))
                        If Not IsNothing(arrItemMinorDefectsAllowed) Then If arrItemMinorDefectsAllowed.Length > intLoop Then _
                            dr(0).Item("MinorDefectsAllowed") = Val(arrItemMinorDefectsAllowed(intLoop))

                        dr(0).Item("RemoveFlag") = 0
                        dr(0).Item("recDirty") = 1
                        GetQRItemDetails = True

                        If Val(arrSizeBreakUP(intLoop)) > 0 And Val(arrShipToBreakUP(intLoop)) > 0 Then
                            If GetShipToSizeDetails(Trim(arrQRItemRowID(intLoop)), Trim(arrPOItemDtlRowID(intLoop))) Then GetQRItemDetails = True
                        ElseIf Val(arrSizeBreakUP(intLoop)) > 0 And Val(arrShipToBreakUP(intLoop)) = 0 Then
                            If GetSizeDetails(Trim(arrQRItemRowID(intLoop)), Trim(arrPOItemDtlRowID(intLoop))) Then GetQRItemDetails = True
                        ElseIf Val(arrSizeBreakUP(intLoop)) = 0 And Val(arrShipToBreakUP(intLoop)) > 0 Then
                            If GetShipToDetails(Trim(arrQRItemRowID(intLoop)), Trim(arrPOItemDtlRowID(intLoop))) Then GetQRItemDetails = True
                        End If
                    End If
                Next
            End If
            ' -------------------------------------------------------------------------------------

            ' ---- Get Checkboxs to remove --------------------------------------------------------
            arrQRItemRowID = Request.Form.GetValues("chkRemovePOItem")
            If Not IsNothing(arrQRItemRowID) Then
                For intLoop = 0 To arrQRItemRowID.Length - 1
                    dr = dtItemHdr.Select("pRowID = '" & arrQRItemRowID(intLoop) & "'")
                    dr(0).Item("RemoveFlag") = 1
                    dr(0).Item("recDirty") = 1
                    GetQRItemDetails = True
                Next
            End If
            ' -------------------------------------------------------------------------------------
        End Function

#Region " Get & Save QRPOItemDtl0 "
        Private Function SaveQRPOItemDtl0(ByVal strQRPODtlID As String) As Boolean
            Dim dlOrder_Qty, dlAvailable_Page, dlAccepted_Page, dlPOSort_Qty, dlPOSort_Page As Double
            Dim Qry, strNewID As String
            Dim drQRPOItem() As DataRow
            drQRPOItem = dtItemHdr.Select("pRowID = '" & Trim(strQRPODtlID) & "'")

            dlOrder_Qty = dlAvailable_Page = dlAccepted_Page = dlPOSort_Qty = dlPOSort_Page = 0

            Qry = "SELECT pRowID FROM QRPOItemDtl0 " & _
            "   WHERE QRHdrID  = '" & Trim(strpRowID) & "' " & _
            "       AND ((QRPOItemDtlID  = '" & Trim(strQRPODtlID) & "') " & _
            "           Or (ItemID  = '" & Trim(drQRPOItem(0).Item("ItemID")) & "' " & _
            "           AND ISNULL(ColorID,'')  = '" & Trim(drQRPOItem(0).Item("ColorID")) & "' ))"
            DataSet = CommonFxn.GetData(Qry)

            dlOrder_Qty = Val(drQRPOItem(0).Item("OrderQty"))
            dlPOSort_Qty = drQRPOItem(0).Item("OrderQty") - drQRPOItem(0).Item("EarlierInspected") - drQRPOItem(0).Item("AcceptedQty")

            If Val(drQRPOItem(0).Item("AvailableQty")) > 0 AndAlso dlOrder_Qty > 0 Then
                dlAvailable_Page = (Val(drQRPOItem(0).Item("AvailableQty")) * 100) / dlOrder_Qty
                dlAvailable_Page = Math.Round(dlAvailable_Page * 100) / 100
            End If

            If Val(drQRPOItem(0).Item("AcceptedQty")) > 0 AndAlso dlOrder_Qty > 0 Then
                dlAccepted_Page = (Val(drQRPOItem(0).Item("AcceptedQty")) * 100) / dlOrder_Qty
                dlAccepted_Page = Math.Round(dlAccepted_Page * 100) / 100
            End If

            If dlPOSort_Qty > 0 AndAlso dlOrder_Qty > 0 Then
                dlPOSort_Page = (dlPOSort_Qty * 100) / dlOrder_Qty
                dlPOSort_Page = Math.Round(dlPOSort_Page * 100) / 100
            End If

            If DataSet.Tables(0).Rows.Count < 1 Then
                strNewID = CommonFxn.GenerateNewID("QRPOItemDtl0")
                Qry = " INSERT INTO QRPOItemDtl0 " & _
                        " ( pRowID, LocID, QRHdrID, QRPOItemDtlID, ItemID, ColorID, " & _
                        " Qty_Unit_Offered_Page, Qty_Unit_Accepted_Page, Qty_Unit_POShort_Qty, Qty_Unit_POShort_Page, " & _
                        " recEnable, recUser ) " & _
                        " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(strpRowID) & "', '" & Trim(strQRPODtlID) & "', '" & Trim(drQRPOItem(0).Item("ItemID")) & "', " & _
                        " " & IIf(Trim(drQRPOItem(0).Item("ColorID")) = "", "NULL", "'" & Trim(drQRPOItem(0).Item("ColorID")) & "'") & ", " & _
                        " " & IIf(dlAvailable_Page <= 0, "NULL", dlAvailable_Page) & ", " & IIf(dlAccepted_Page <= 0, "NULL", dlAccepted_Page) & ", " & _
                        " " & IIf(dlPOSort_Qty <= 0, "NULL", dlPOSort_Qty) & ", " & IIf(dlPOSort_Page <= 0, "NULL", dlPOSort_Page) & ",  " & _
                        "  1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            Else
                Qry = " UPDATE QRPOItemDtl0 SET " & _
                    " Qty_Unit_Offered_Page = " & IIf(dlAvailable_Page <= 0, "NULL", dlAvailable_Page) & ", " & _
                    " Qty_Unit_Accepted_Page = " & IIf(dlAccepted_Page <= 0, "NULL", dlAccepted_Page) & ", " & _
                    " Qty_Unit_POShort_Qty = " & IIf(dlPOSort_Qty <= 0, "NULL", dlPOSort_Qty) & ", " & _
                    " Qty_Unit_POShort_Page = " & IIf(dlPOSort_Page <= 0, "NULL", dlPOSort_Page) & ", " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " WHERE pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            End If

            Return True
        End Function
#End Region

#Region " Get & Save Size Group "
        Private Function SaveSizeDetails(ByVal strQRPODtlID As String) As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String
            Dim drSize() As DataRow
            drSize = dtSize.Select("QRPOItemDtlID = '" & Trim(strQRPODtlID) & "'")

            For i = 0 To drSize.Length - 1
                Qry = "Select pRowID From QRPOItemSizeDtl " & _
                    " Where QRPOItemDtlID  = '" & Trim(strQRPODtlID) & "' " & _
                    "       And SizeID  = '" & Trim(drSize(i).Item("SizeID")) & "' "
                DataSet = CommonFxn.GetData(Qry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If drSize(i).Item("AvailableQty") + drSize(i).Item("AcceptedQty") > 0 Then
                        strNewID = CommonFxn.GenerateNewID("QRPOItemSizeDtl")
                        Qry = "Insert into QRPOItemSizeDtl " & _
                                " ( pRowID, LocID, QRPOItemDtlID, SizeID, AvailableQty, AcceptedQty, " & _
                                " recDirty, recEnable, recAddUser, recUser ) " & _
                                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(drSize(i).Item("QRPOItemDtlID")) & "', " & _
                                " '" & Trim(drSize(i).Item("SizeID")) & "', " & _
                                " " & drSize(i).Item("AvailableQty") & ", " & _
                                " " & drSize(i).Item("AcceptedQty") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                Else
                    If drSize(i).Item("AvailableQty") + drSize(i).Item("AcceptedQty") > 0 Then
                        Qry = "Update QRPOItemSizeDtl Set " & _
                            " AvailableQty = " & drSize(i).Item("AvailableQty") & ", " & _
                            " AcceptedQty = " & drSize(i).Item("AcceptedQty") & ", " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    Else
                        Qry = "Delete QRPOItemSizeDtl " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetSizeDetails(ByVal strQRPODtlID As String, ByVal strPOItemDtlRowID As String) As Boolean
            Dim intSzLoop As Integer
            Dim arrSizeID(), arrSzAvailableQty(), arrSzAcceptedQty() As String
            Dim drNew, drSz() As DataRow

            arrSizeID = Request.Form.GetValues("hdSzSizeID" & strPOItemDtlRowID)
            arrSzAvailableQty = Request.Form.GetValues("txtSzAvailableQty" & strPOItemDtlRowID)
            arrSzAcceptedQty = Request.Form.GetValues("txtSzAcceptedQty" & strPOItemDtlRowID)

            If IsNothing(arrSizeID) Then Return False

            For intSzLoop = 0 To arrSizeID.Length - 1
                drSz = dtSize.Select("QRPOItemDtlID = '" & Trim(strQRPODtlID) & "' " & _
                    " And SizeID = '" & Trim(arrSizeID(intSzLoop)) & "'")

                If drSz.Length < 1 Then
                    drNew = dtSize.NewRow()
                    drNew.Item("QRPOItemDtlID") = Trim(strQRPODtlID)
                    drNew.Item("SizeID") = Trim(arrSizeID(intSzLoop))
                    drNew.Item("AvailableQty") = Val(arrSzAvailableQty(intSzLoop))
                    drNew.Item("AcceptedQty") = Val(arrSzAcceptedQty(intSzLoop))
                    dtSize.Rows.Add(drNew)
                    GetSizeDetails = True
                Else
                    If drSz(0).Item("AvailableQty") <> Val(arrSzAvailableQty(intSzLoop)) _
                            Or drSz(0).Item("AcceptedQty") <> Val(arrSzAcceptedQty(intSzLoop)) Then
                        drSz(0).Item("AvailableQty") = Val(arrSzAvailableQty(intSzLoop))
                        drSz(0).Item("AcceptedQty") = Val(arrSzAcceptedQty(intSzLoop))
                        GetSizeDetails = True
                    End If
                End If
            Next

        End Function
#End Region

#Region " Get & Save Ship To Details "
        Private Function SaveShipToDetails(ByVal strQRPODtlID As String) As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String
            Dim drSize() As DataRow
            drSize = dtShipTo.Select("QRPOItemDtlID = '" & Trim(strQRPODtlID) & "'")

            For i = 0 To drSize.Length - 1
                Qry = "Select pRowID From QRPOItemShipToDtl " & _
                    " Where QRPOItemDtlID  = '" & Trim(strQRPODtlID) & "' " & _
                    "       And ShipToID  = '" & Trim(drSize(i).Item("ShipToID")) & "' "
                DataSet = CommonFxn.GetData(Qry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If drSize(i).Item("AvailableQty") + drSize(i).Item("AcceptedQty") > 0 Then
                        strNewID = CommonFxn.GenerateNewID("QRPOItemShipToDtl")
                        Qry = "Insert into QRPOItemShipToDtl " & _
                                " ( pRowID, LocID, QRPOItemDtlID, ShipToID, AvailableQty, AcceptedQty, " & _
                                " recDirty, recEnable, recAddUser, recUser ) " & _
                                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(drSize(i).Item("QRPOItemDtlID")) & "', " & _
                                " '" & Trim(drSize(i).Item("ShipToID")) & "', " & _
                                " " & drSize(i).Item("AvailableQty") & ", " & _
                                " " & drSize(i).Item("AcceptedQty") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                Else
                    If drSize(i).Item("AvailableQty") + drSize(i).Item("AcceptedQty") > 0 Then
                        Qry = "Update QRPOItemShipToDtl Set " & _
                            " AvailableQty = " & drSize(i).Item("AvailableQty") & ", " & _
                            " AcceptedQty = " & drSize(i).Item("AcceptedQty") & ", " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    Else
                        Qry = "Delete QRPOItemShipToDtl " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetShipToDetails(ByVal strQRPODtlID As String, ByVal strPOItemDtlRowID As String) As Boolean
            Dim intSzLoop As Integer
            Dim arrShipToID(), arrSzAvailableQty(), arrSzAcceptedQty() As String
            Dim drNew, drSz() As DataRow

            arrShipToID = Request.Form.GetValues("hdSzShipToID" & strPOItemDtlRowID)
            arrSzAvailableQty = Request.Form.GetValues("txtSzAvailableQty" & strPOItemDtlRowID)
            arrSzAcceptedQty = Request.Form.GetValues("txtSzAcceptedQty" & strPOItemDtlRowID)
            If IsNothing(arrShipToID) Then Return False

            For intSzLoop = 0 To arrShipToID.Length - 1
                drSz = dtShipTo.Select("QRPOItemDtlID = '" & Trim(strQRPODtlID) & "' " & _
                    " And ShipToID = '" & Trim(arrShipToID(intSzLoop)) & "'")

                If drSz.Length < 1 Then
                    drNew = dtShipTo.NewRow()
                    drNew.Item("QRPOItemDtlID") = Trim(strQRPODtlID)
                    drNew.Item("ShipToID") = Trim(arrShipToID(intSzLoop))
                    drNew.Item("AvailableQty") = Val(arrSzAvailableQty(intSzLoop))
                    drNew.Item("AcceptedQty") = Val(arrSzAcceptedQty(intSzLoop))
                    dtShipTo.Rows.Add(drNew)
                    GetShipToDetails = True
                Else
                    If drSz(0).Item("AvailableQty") <> Val(arrSzAvailableQty(intSzLoop)) _
                            Or drSz(0).Item("AcceptedQty") <> Val(arrSzAcceptedQty(intSzLoop)) Then
                        drSz(0).Item("AvailableQty") = Val(arrSzAvailableQty(intSzLoop))
                        drSz(0).Item("AcceptedQty") = Val(arrSzAcceptedQty(intSzLoop))
                        GetShipToDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Get & Save Ship To & Size Details "
        Private Function SaveShipToSizeDetails(ByVal strQRPODtlID As String) As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String
            Dim drSize() As DataRow
            drSize = dtShipToSize.Select("QRPOItemDtlID = '" & Trim(strQRPODtlID) & "'")

            For i = 0 To drSize.Length - 1
                Qry = "Select pRowID From QRPOItemShipToSizeDtl " & _
                    " Where QRPOItemDtlID  = '" & Trim(strQRPODtlID) & "' " & _
                    "       And ShipToID  = '" & Trim(drSize(i).Item("ShipToID")) & "' " & _
                    "       And SizeID  = '" & Trim(drSize(i).Item("SizeID")) & "' "
                DataSet = CommonFxn.GetData(Qry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If drSize(i).Item("AvailableQty") + drSize(i).Item("AcceptedQty") > 0 Then
                        strNewID = CommonFxn.GenerateNewID("QRPOItemShipToSizeDtl")
                        Qry = "Insert into QRPOItemShipToSizeDtl " & _
                                " ( pRowID, LocID, QRPOItemDtlID, ShipToID, SizeID, AvailableQty, AcceptedQty, " & _
                                " recDirty, recEnable, recAddUser, recUser ) " & _
                                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(drSize(i).Item("QRPOItemDtlID")) & "', " & _
                                " '" & Trim(drSize(i).Item("ShipToID")) & "', " & _
                                " '" & Trim(drSize(i).Item("SizeID")) & "', " & _
                                " " & drSize(i).Item("AvailableQty") & ", " & _
                                " " & drSize(i).Item("AcceptedQty") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                Else
                    If drSize(i).Item("AvailableQty") + drSize(i).Item("AcceptedQty") > 0 Then
                        Qry = "Update QRPOItemShipToSizeDtl Set " & _
                            " AvailableQty = " & drSize(i).Item("AvailableQty") & ", " & _
                            " AcceptedQty = " & drSize(i).Item("AcceptedQty") & ", " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    Else
                        Qry = "Delete QRPOItemShipToSizeDtl " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetShipToSizeDetails(ByVal strQRPODtlID As String, ByVal strPOItemDtlRowID As String) As Boolean
            Dim intSzLoop As Integer
            Dim arrSizeID(), arrShipToID(), arrSzAvailableQty(), arrSzAcceptedQty() As String
            Dim drNew, drSz() As DataRow

            arrSizeID = Request.Form.GetValues("hdSzSizeID" & strPOItemDtlRowID)
            arrShipToID = Request.Form.GetValues("hdSzShipToID" & strPOItemDtlRowID)
            arrSzAvailableQty = Request.Form.GetValues("txtSzAvailableQty" & strPOItemDtlRowID)
            arrSzAcceptedQty = Request.Form.GetValues("txtSzAcceptedQty" & strPOItemDtlRowID)
            If IsNothing(arrSizeID) Then Return False

            For intSzLoop = 0 To arrSizeID.Length - 1
                drSz = dtShipToSize.Select("QRPOItemDtlID = '" & Trim(strQRPODtlID) & "' " & _
                    " And ShipToID = '" & Trim(arrShipToID(intSzLoop)) & "' " & _
                    " And SizeID = '" & Trim(arrSizeID(intSzLoop)) & "'")

                If drSz.Length < 1 Then
                    drNew = dtShipToSize.NewRow()
                    drNew.Item("QRPOItemDtlID") = Trim(strQRPODtlID)
                    drNew.Item("ShipToID") = Trim(arrShipToID(intSzLoop))
                    drNew.Item("SizeID") = Trim(arrSizeID(intSzLoop))
                    drNew.Item("AvailableQty") = Val(arrSzAvailableQty(intSzLoop))
                    drNew.Item("AcceptedQty") = Val(arrSzAcceptedQty(intSzLoop))
                    dtShipToSize.Rows.Add(drNew)
                    GetShipToSizeDetails = True
                Else
                    If drSz(0).Item("AvailableQty") <> Val(arrSzAvailableQty(intSzLoop)) _
                            Or drSz(0).Item("AcceptedQty") <> Val(arrSzAcceptedQty(intSzLoop)) Then
                        drSz(0).Item("AvailableQty") = Val(arrSzAvailableQty(intSzLoop))
                        drSz(0).Item("AcceptedQty") = Val(arrSzAcceptedQty(intSzLoop))
                        GetShipToSizeDetails = True
                    End If
                End If
            Next
        End Function
#End Region

        Private Function UpdatePOTnA(ByVal strNewStatus As String, ByVal IsStatusChanged As Boolean) As Boolean
            Dim intLoop As Integer
            Dim strQry As String

            For intLoop = 0 To dtItemHdr.Rows.Count - 1
                ' ---- If Accepted Full - Update POTnA->Activity->ActualDt with InspectionDT ------------------------------------
                If dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") = 0 And InStr("--40--45--50--", Trim(strNewStatus)) > 0 And dtItemHdr.Rows(intLoop).Item("RemoveFlag") < 1 Then
                    strQry = " Update POTnA Set  " & _
                        " ActualDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat), intDtFormat) & ", " & _
                        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & dtItemHdr.Rows(intLoop).Item("POTnARowID") & "'"
                    CommonFxn.ExecuteQuery(strQry)
                ElseIf InStr("--40--45--50--", Trim(strNewStatus)) < 1 Then
                    ' ---- If this is the only Inspection, Reset PO TnA ----------------
                    POFxn.ResetQROnePOTnA(dtHdr.Rows(0).Item("pRowID"), dtHdr.Rows(0).Item("ActivityID"), dtItemHdr.Rows(intLoop).Item("POItemDtlRowID"), dtItemHdr.Rows(intLoop).Item("POTnARowID"))
                    ' ------------------------------------------------------------------
                End If
                ' ---------------------------------------------------------------------------------------------------------------
                If Not IsStatusChanged Then Continue For

                ' ---- If Plan Ready - Update POTnA->Activity->TargetDt with InspectionDT ---------------------------------------
                'If InStr("--10--", Trim(strNewStatus)) > 0 Then
                '   ******************** Verify, if POTnA can be updated ********************
                '          If InspectionDt > POTnA.TnAEndDate Then Return False 
                '   *************************************************************************
                '    strQry = " Update POTnA Set  " & _
                '        " TargetDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat), intDtFormat) & ", " & _
                '        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                '        " Where pRowID = '" & dtItemHdr.Rows(intLoop).Item("POTnARowID") & "'"
                '    CommonFxn.ExecuteQuery(strQry)
                'End If
                ' ---------------------------------------------------------------------------------------------------------------

                ' ---- Update POTnA->Activity->Comments -------------------------------------------------------------------------
                If InStr("--40--45--50--", Trim(strNewStatus)) > 0 Then           ' Accepted or Accepted with Deviation
                    strQry = "" & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection is " _
                        & IIf(dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") = 0, "Completed", "Accepted")
                    If dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed") _
                        Or dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed") _
                        Or dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed") Then
                        strQry &= ", but Failed"
                    End If
                    strQry &= "." & Chr(13) & Chr(13)

                    strQry &= "" & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " is " & IIf(Trim(strNewStatus) = "50", "Accepted with Deviation", "Accepted") _
                        & " on " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & Chr(13) & Chr(13)
                    strQry &= "Summary:" _
                        & Chr(13) & " PO Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "," _
                        & Chr(13) & " Balance Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected"), "##,##0.####") & "," _
                        & Chr(13) & " Available Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "##,##0.####") & "," _
                        & Chr(13) & " Accepted Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "##,##0.####") & ". " & Chr(13) & Chr(13)

                    If dtItemHdr.Rows(intLoop).Item("AcceptedQty") > dtItemHdr.Rows(intLoop).Item("AvailableQty") Then
                        strQry &= Chr(13) & "Accepted Quantity is MORE than the Available Quantity."
                    End If
                    If dtItemHdr.Rows(intLoop).Item("AcceptedQty") > dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected") Then
                        strQry &= Chr(13) & "Accepted Quantity is MORE than the PO Balance Quantity."
                    End If
                    If dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("CriticalDefect") > 0 Then
                        strQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefect"), "##,##0") & " pieces have Critical Defects."
                    ElseIf dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("MajorDefect") > 0 Then
                        strQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("MajorDefect"), "##,##0") & " pieces have Major Defects."
                    ElseIf dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("MinorDefect") > 0 Then
                        strQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("MinorDefect"), "##,##0") & " pieces have Minor Defects."
                    End If

                ElseIf InStr("--60--62--", Trim(strNewStatus)) > 0 Then ' Rejected / Resubmit
                    strQry = "Lot Rejected." & Chr(34) & Chr(13) _
                        & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " done on " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & " is Rejected."

                ElseIf Trim(strNewStatus) = "20" Then           ' Plan Aborted
                    strQry = "Inspection Aborted." & Chr(34) & Chr(13) _
                        & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & " has been Aborted."

                ElseIf Trim(strNewStatus) = "10" Then           ' Plan Ready
                    strQry = "Inspection Planned." & Chr(34) & Chr(13) _
                        & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " is planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & "."
                Else                                                            ' Making A Plan or Feedback Inprogress
                    strQry = ""
                End If
                If Trim(strQry) <> "" Then POFxn.InsertComment("41", dtItemHdr.Rows(intLoop).Item("POTnARowID"), strQry)
                ' ---------------------------------------------------------------------------------------------------------------
            Next

            POFxn.UpdateShipValue(strpRowID, 8)
            Return True
        End Function

#End Region

#Region " Get & Save Comments "
        Private Function SaveQRComments() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtQRComment.Rows.Count - 1
                If Trim(dtQRComment.Rows(i).Item("pRowID")) = "" Then
                    If Trim(dtQRComment.Rows(i).Item("Comments")) <> "" And Val(dtQRComment.Rows(i).Item("RemoveFlag")) = 0 Then    ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("QRFeedbackComments")
                        strQry = "Insert into QRFeedbackComments ( pRowID, LocID, QRHdrID, " & _
                            " Comments, recAddUser, recDirty, recEnable, recUser) " & _
                            " Values ('" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " '" & Replace(Trim(dtQRComment.Rows(i).Item("Comments")), "'", "''") & "', " & _
                            " '" & CommonFxn.User.ID & "', 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Insertion", "QRFeedbackComments") < 0 Then
                            ErrorCode2Msg("Could not Insert Inspectoon Report Comments!")
                            Return False
                        End If
                    End If
                Else
                    If Trim(dtQRComment.Rows(i).Item("Comments")) <> "" And Val(dtQRComment.Rows(i).Item("RemoveFlag")) = 0 Then    ' Update
                        strQry = "Update QRFeedbackComments Set " & _
                            " Comments = '" & Replace(Trim(dtQRComment.Rows(i).Item("Comments")), "'", "''") & "', " & _
                            " recDt=getDate(), recEnable=1, recDirty=1, recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & dtQRComment.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry, dtQRComment.Rows(i).Item("pRowID"), "Updation of QRFeedbackComments", "QualityDefectDtl") < 0 Then
                            ErrorCode2Msg("Could not Update Inspectoon Report Comments!")
                            Return False
                        End If
                    Else                                                                                                            ' Delete
                        strQry = "Delete QRFeedbackComments " & _
                            " Where pRowID='" & dtQRComment.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry, dtQRComment.Rows(i).Item("pRowID"), "Updation of QRFeedbackComments", "QualityDefectDtl") < 0 Then
                            ErrorCode2Msg("Could not Delete Inspectoon Report Comments!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetQRComments() As Boolean
            Dim arrRow(), arrType() As String
            Dim intType As Integer
            Dim drCommentsDetail(), drCommentsNew As DataRow

            If Trim(Request("hdQRInspectionComments_Save")) = "" Then Return True

            arrType = Split(Request("hdQRInspectionComments_Save"), "|~!")
            If IsNothing(arrType) Then Return True

            For intType = 0 To arrType.Length - 1
                arrRow = Split(arrType(intType), "!~|")
                If arrRow.Length < 3 Then ReDim Preserve arrRow(2)

                'If IsNothing(arrRow) Then
                drCommentsDetail = dtQRComment.Select("pRowID='" & Trim(arrRow(0)) & "'")
                If drCommentsDetail.Length = 0 Then
                    drCommentsNew = dtQRComment.NewRow()
                    drCommentsNew.Item("pRowID") = ""
                    drCommentsNew.Item("Comments") = Trim(arrRow(1))
                    drCommentsNew.Item("RemoveFlag") = Val(arrRow(2))
                    dtQRComment.Rows.Add(drCommentsNew)
                    GetQRComments = True
                Else
                    If drCommentsDetail(0).Item("Comments") <> Trim(arrRow(1)) _
                            Or drCommentsDetail(0).Item("RemoveFlag") <> Val(arrRow(2)) Then
                        drCommentsDetail(0).Item("Comments") = Trim(arrRow(1))
                        drCommentsDetail(0).Item("RemoveFlag") = Val(arrRow(2))
                        GetQRComments = True
                    End If
                End If

            Next
        End Function
#End Region

#End Region

#Region " Delete Inspection "
        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            If Not POFxn.RemoveQualityReport(strpRowID) Then
                ErrorCode2Msg("Could not delete Inspection Details")
                intCloseMe = 0
                Exit Sub
            End If
            ErrorCode2Msg()
            intCloseMe = 1
            blnRefresh = True : blnSendEmail = False
        End Sub
#End Region

#Region " Rework Section "
        Protected Sub btnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            UpdatePOTnA(IIf(Val(dtHdr.Rows(0).Item("Status")) > 30, "30", "00"), True)
            strQry = " Update QRFeedbackHdr Set " & _
               " Status = '" & IIf(Val(dtHdr.Rows(0).Item("Status")) > 30, "30", "00") & "', " & _
               " recApproveDt = null, recApproveUser = null, VendorAcceptanceOn = null, VendorAcceptanceIntimation = null, " & _
               " recDirty=1, recEnable=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
               " Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "QRFeedbackHdr") < 0 Then
                ErrorCode2Msg("Could not Update Header Information !!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            CommonFxn.ExecuteQuery("Commit Tran")

            LoadDataTables()
            ErrorCode2Msg("")
            blnRefresh = True : blnSendEmail = False
            'cboStatus.SelectedValue = dtHdr.Rows(0).Item("Status")

            FrontObject.FindDropDown(cboStatus, dtHdr.Rows(0).Item("Status"))

        End Sub
#End Region

#Region " QA Approval "
        Protected Sub btnQAApproval_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnQAApproval.ServerClick
            If Not POFxn.SetQRApproveStatus(Trim(strpRowID), UCase(sender.Value) = "APPROVE") Then Exit Sub

            LoadDataTables()
            ErrorCode2Msg("")
            blnRefresh = True : blnSendEmail = False
        End Sub
#End Region

#Region " Archieved Code "
        'Public Sub DisplayPOItemDetailsV2()
        '    If Trim(dtHdr.Rows(0).Item("pRowId")) = "" Then Exit Sub

        '    Dim intTotalColumn, intCartonColumn, intDefectColumn As Integer

        '    intCartonColumn = 0 : intDefectColumn = 0
        '    If blnShowCartons Then intCartonColumn = 2 + IIf(int2InspectCartons = 9, 0, 1)
        '    If blnShowDefects Then intDefectColumn = 3
        '    intTotalColumn = 15 + intCartonColumn + intDefectColumn

        '    ' ========= PO Item Details ======================================================================
        '    Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

        '    ' ---- Title --------------------------------------------------
        '    Response.Write("<tr class='silver' height='24'>")
        '    Response.Write("<td nowrap align='left' class='BorderLeftSilver BorderTopSilver BorderBottomWhite questions Bold SmallCaps' colspan='" & (intTotalColumn - 1) & "'>&nbsp;PO Details&nbsp;</td>")
        '    Response.Write("<td nowrap align='right' class='BorderRightSilver BorderTopSilver BorderBottomWhite' valign='middle'>&nbsp;")
        '    If intMode > 0 Then
        '        Response.Write("<input id='btnAddPODetails' name='btnAddPODetails' class='InputTopButton AncHomePage' type='button' value='Add' onclick=javascript:OpenPOItemHelp() />")
        '    End If
        '    Response.Write("&nbsp;")
        '    Response.Write("</td>")
        '    Response.Write("</tr>")
        '    ' -------------------------------------------------------------

        '    ' ---- Column Heading -----------------------------------------
        '    ' Row 1
        '    Response.Write("<tr height='22'>")
        '    Response.Write("<td nowrap colspan='7' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderBottomWhite Bold XXSmall'>Purchase Order Details</td>")
        '    Response.Write("<td nowrap colspan='5' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Item Details</td>")
        '    If intCartonColumn > 0 Then Response.Write("<td nowrap colspan='" & intCartonColumn & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Carton Details</td>")
        '    If intDefectColumn > 0 Then Response.Write("<td nowrap colspan='" & intDefectColumn & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Defective Pieces</td>")
        '    Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Accepted<br />Quantity</td>")
        '    Response.Write("<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Further<br />Inspection<br />Required<br />for Balance<br />Quantity")
        '    If intMode > 0 And dtItemHdr.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAllFurtherInspectionReqd' value='1' onclick='checkAllFurtherInspectionReqd(this.checked)' />")
        '    Response.Write("</td>")
        '    Response.Write("<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Remove")
        '    If intMode > 0 And dtItemHdr.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemovePOItem, this.checked)'>")
        '    Response.Write("</td>")
        '    Response.Write("</tr>")

        '    ' Row 2
        '    Response.Write("<tr height='22'>")
        '    Response.Write("<td align='center' valign='middle' nowrap rowspan='2' colspan='2' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>PO<br />No.</td>")
        '    Response.Write("<td align='center' valign='middle' nowrap rowspan='2' colspan='3' class='silver BorderRightWhite Bold XXSmall'>Item<br />Reference</td>")
        '    Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>Target<br />Date</td>")
        '    Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>")
        '    Response.Write("Order<br />Qty")
        '    If intMode > 0 Then Response.Write("<br /><IMG style='CURSOR: pointer' onclick='javascript:CopyPOQty()' alt='Copy PO Qty to Available Qty' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/redo.gif' name='imgCopy' TabIndex='83'>")
        '    Response.Write("</td>")
        '    Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Inspected<br />Till Date</td>")
        '    Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Available<br />Quantity</td>")
        '    Response.Write("<td nowrap colspan='2' rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>To Inspect<br />Quantity</td>")
        '    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Inspected<br />Quantity</td>")
        '    If intCartonColumn > 0 Then
        '        Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Cartons<br />Packed</td>")
        '        If intCartonColumn > 2 Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>To Inspect<br />Cartons</td>")
        '        Response.Write("<td nowrap rowspan='" & IIf(intCartonColumn > 2, 1, 2) & "' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Cartons<br />Inspected</td>")
        '    End If
        '    If intDefectColumn > 0 Then
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Critical</td>")
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Major</td>")
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Minor</td>")
        '    End If
        '    Response.Write("</tr>")

        '    ' Row 3
        '    Response.Write("<tr height='22'>")
        '    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '    Response.Write("<input type='checkbox' id='chkAutoFillQty' name='chkAutoFillQty' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillQty") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, document.Form1.txtInspectedQty, document.Form1.txtToInspectQty, 0)' />")
        '    Response.Write("</td>")

        '    If intCartonColumn > 2 Then
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '        Response.Write("<input type='checkbox' id='chkAutoFillCarton' name='chkAutoFillCarton' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillCarton") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, document.Form1.txtCartonsInspected, document.Form1.txtToInspectCartons, 1)' />")
        '        Response.Write("</td>")
        '    End If

        '    If intDefectColumn > 0 Then
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '        Response.Write("<input type='text' id='txtCriticalDefectsAllowed' name='txtCriticalDefectsAllowed' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("CritialDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '        Response.Write("</td>")

        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '        Response.Write("<input type='text' id='txtMajorDefectsAllowed' name='txtMajorDefectsAllowed' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("MajorDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '        Response.Write("</td>")

        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '        Response.Write("<input type='text' id='txtMinorDefectsAllowed' name='txtMinorDefectsAllowed' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("MinorDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '        Response.Write("</td>")
        '    End If

        '    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '    Response.Write("<input type='checkbox' id='chkAutoFillAcceptedQty' name='chkAutoFillAcceptedQty' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillAcceptedQty") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, document.Form1.txtAcceptedQty, document.Form1.txtAvailableQty, 2)' />")
        '    Response.Write("</td>")

        '    Response.Write("</tr>")
        '    ' -------------------------------------------------------------

        '    ' ==== Details Band =================================================================================
        '    Dim blnSizeBreakUP As Boolean
        '    Dim strPONo, strItemRef, strLastPONo, strValue, strValue2, strSizeWiseQty As String
        '    Dim POStatus, ItemStatus, strToolTip, strItemBody As String
        '    Dim intTargetFail, i, intNoOfSizes As Integer
        '    Dim dr() As DataRow

        '    strPONo = "" : strLastPONo = "" : strValue = "" : intTargetFail = 0
        '    POStatus = "" : ItemStatus = "" : strToolTip = ""
        '    For intLoop = 0 To dtItemHdr.Rows.Count - 1
        '        ' -- Compute Size Break-up string -----------
        '        intNoOfSizes = 0 : strSizeWiseQty = ""
        '        dr = dtSize.Select("QRPOItemDtlID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'")
        '        For i = 0 To dr.Length - 1
        '            intNoOfSizes += 1
        '            strSizeWiseQty &= IIf(Trim(strSizeWiseQty) = "", "", "|") _
        '                & dr(i).Item("SizeID") _
        '                & "~" & Format(dr(i).Item("AvailableQty"), "0.####") _
        '                & "~" & Format(dr(i).Item("AcceptedQty"), "0.####")
        '        Next
        '        If intNoOfSizes < 0 Then intNoOfSizes = 1
        '        blnSizeBreakUP = blnShowSizeQty And Trim(dtItemHdr.Rows(intLoop).Item("POSizeGroupID")) <> "" _
        '            And Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")) <> ""
        '        ' -------------------------------------------

        '        ' PO No.
        '        POStatus = IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "65", "0", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "50", Chr(251), IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "20", "I", "1")))
        '        ItemStatus = IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "65", "0", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "50", Chr(251), IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "20", "I", "1")))
        '        strPONo = IIf(Trim(dtItemHdr.Rows(intLoop).Item("PONO")) <> "", Trim(dtItemHdr.Rows(intLoop).Item("PONO")), Trim(dtItemHdr.Rows(intLoop).Item("IIPONO")))
        '        strItemRef = IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
        '        If Trim(strItemRef) = "" Then strItemRef = FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)

        '        ' ------ Build Tooltip Text --------------------------------------------------
        '        strItemBody = ""
        '        If Trim(dtItemHdr.Rows(intLoop).Item("PONO")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "76~31~16", "76~21~16"))) & " No.:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("PONO")), "'", "&#039;") & "<br />"
        '        strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtItemHdr.Rows(intLoop).Item("IIPONO")) & "<br />"
        '        strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("POID")), 3) & "<br />"
        '        If Val(dtItemHdr.Rows(intLoop).Item("POType")) < 50 And Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
        '        If (Val(dtItemHdr.Rows(intLoop).Item("POType")) < 20 Or Val(dtItemHdr.Rows(intLoop).Item("POType")) > 30) And Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>Vendor Ref:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
        '        strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)), "'", "&#039;")
        '        If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemBody &= " (" & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")), "'", "&#039;") & ")"
        '        strItemBody &= "<br /><br />"

        '        If dtItemHdr.Rows(intLoop).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtItemHdr.Rows(intLoop).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
        '        If Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")) & "<br />"
        '        If dtItemHdr.Rows(intLoop).Item("POStatus") > 0 Then
        '            strItemBody &= "<span class=ErrorMessage>" _
        '            & "<b>PO is " & IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "50", "Cancelled", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
        '        End If
        '        If dtItemHdr.Rows(intLoop).Item("ItemStatus") > 0 Then
        '            strItemBody &= "<span class=ErrorMessage>" _
        '            & "<b>Item is " & IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "50", "Cancelled", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
        '        End If
        '        strItemBody &= "<br />"

        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("EndDt")) Then strItemBody &= "<b>TnA End Date:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt"), intDtFormat, True, False) & "<br />"
        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) Then
        '            strItemBody &= "<span class=ErrorMessage>" _
        '            & "<b>" & FrontObject.ConvertInt2String(dtItemHdr.Rows(intLoop).Item("NoOfExtension")) & " Extention:</b> " _
        '            & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, False) _
        '            & "</span><br />"
        '        End If
        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>ETD:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<br />"
        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt")) Then
        '            strItemBody &= "<span " & IIf(IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>Conf. Delivery:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
        '        End If
        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>Ex-Factory:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "<br />"


        '        strToolTip = ""
        '        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
        '            strToolTip = "title='header=[" & Replace(strPONo, "'", "&#039;") & "&nbsp;-&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" & "] " _
        '                & "body=[<span>" & strItemBody & "</span>]'"
        '        End If
        '        ' ----------------------------------------------------------------------------

        '        Response.Write("<tr>")

        '        ' PO No.
        '        Response.Write("<td " & strToolTip & " width='1%' align='left' valign='top' class='BorderLeftSilver BorderBottom yellow'>")
        '        If strLastPONo <> strPONo And Trim(POStatus) <> "" Then
        '            Response.Write("<span style='Font-Family: Wingdings; Font-Size: xx-small' >" & POStatus & "</span>")
        '        Else : Response.Write("&nbsp;")
        '        End If
        '        Response.Write("</td>")

        '        Response.Write("<td " & strToolTip & " align='left' valign='top' class='BorderRight BorderBottom yellow'>")
        '        If strLastPONo <> strPONo Then
        '            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='" & IIf(POStatus = "1", "questions", "ErrorMessage") & "'>" & strPONo & "</a>")
        '        End If
        '        Response.Write("<input type='hidden' name='hdItemRowID' id='hdItemRowID' value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "' />")
        '        Response.Write("<input type='hidden' name='hdItemPONo' id='hdItemPONo' value='" & strPONo & "' />")
        '        Response.Write("<input type='hidden' name='hdMRName' id='hdMRName' value='" & Replace(dtItemHdr.Rows(intLoop).Item("MRName"), "'", "&#39;") & "' />")
        '        Response.Write("&nbsp;</td>")

        '        ' Item Reference
        '        Response.Write("<td " & strToolTip & " nowrap width='1%' align='right' valign='top' class='BorderBottom yellow'>")
        '        If Trim(ItemStatus) <> "" Then
        '            Response.Write("<span style='Font-Family: Wingdings; Font-Size: xx-small'>" & ItemStatus & "</span>")
        '        Else : Response.Write("&nbsp;")
        '        End If
        '        Response.Write("</td>")

        '        strValue2 = ""
        '        If Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strValue2 &= Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef"))
        '        strValue = strValue2
        '        If Trim(strValue2) <> "" Then strValue &= " ("
        '        strValue &= FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)
        '        If Trim(strValue2) <> "" Then strValue &= ")"
        '        If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
        '        If Trim(dtItemHdr.Rows(intLoop).Item("POSizeGroupID")) = "" And Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr")) <> "" Then
        '            strValue &= ", " & Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr"))
        '        End If

        '        Response.Write("<td " & strToolTip & " nowrap colspan='2' align='left' valign='top' class='BorderRight BorderBottom yellow'>")
        '        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='" & IIf(ItemStatus = "1", "questions", "ErrorMessage") & "'>")
        '        Response.Write(strValue)
        '        Response.Write("<input type='hidden' name='hdItemRefNo' id='hdItemRefNo' value='" & strValue & "' />")
        '        Response.Write("</a>&nbsp;</td>")

        '        ' Target Date
        '        If Not IsDBNull(dtItemHdr.Rows(0).Item("EstimatedDt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EstimatedDt"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ExFactory")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ConfirmDelDt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("DeliveryDt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("DeliveryDt"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("BuyerPODt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("BuyerPODt"), intDtFormat, True, False)
        '        Else
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ReciptDate"), intDtFormat, True, False)
        '        End If

        '        Response.Write("<td " & strToolTip & " nowrap align='center' valign='middle' class='BorderRight BorderBottom yellow'>")
        '        If Trim(dtItemHdr.Rows(intLoop).Item("POTnARowID")) = "" Then
        '            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
        '            intTargetFail = 0
        '        Else
        '            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POItemDtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302016000", "301016000") & Chr(34) & ")' class='" & IIf(dtItemHdr.Rows(intLoop).Item("TnANotDoneCount") > 0, "ErrorMessage", "questions") & "'>")
        '            intTargetFail = IIf(dtItemHdr.Rows(intLoop).Item("TnANotDoneCount") > 0, 1, 0)
        '        End If
        '        Response.Write(strValue)
        '        Response.Write("</a>")
        '        Response.Write("<input type='hidden' name='hdTarget' id='hdTarget' value='" & intTargetFail & "' />")
        '        Response.Write("<input type='hidden' name='hdPOStatus' id='hdPOStatus' value='" & IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") > 0, dtItemHdr.Rows(intLoop).Item("ItemStatus"), Val(dtItemHdr.Rows(intLoop).Item("POStatus"))) & "' />")
        '        Response.Write("<input type='hidden' name='hdTnAEndDt' id='hdTnAEndDt' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt"), intDtFormat) & "' />")
        '        Response.Write("&nbsp;</td>")

        '        ' Order Qty
        '        Response.Write("<td " & strToolTip & " align='right' valign='middle' class='BorderRight BorderBottom yellow'>")
        '        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
        '        Response.Write(Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "</a>")
        '        Response.Write("<input type='hidden' name='hdOrderQty' id = 'hdOrderQty' value='" & dtItemHdr.Rows(intLoop).Item("OrderQty") & "' >")
        '        Response.Write("</td>")

        '        ' Inspected-T-D
        '        Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom questions yellow'>")
        '        If dtItemHdr.Rows(intLoop).Item("OtherQualityReportCount") > 0 Then
        '            Response.Write("<a class='AncHomePage' href=javascript:CallForm('HIS','" & dtItemHdr.Rows(intLoop).Item("POItemDtlRowID") & "','" & dtHdr.Rows(0).Item("ActivityID") & "')>")
        '        End If
        '        Response.Write("" & Format(dtItemHdr.Rows(intLoop).Item("EarlierInspected"), "0.####") & "</a>")
        '        Response.Write("<input type='hidden' name='hdEarlierInspected' id = 'hdEarlierInspected' value='" & dtItemHdr.Rows(intLoop).Item("EarlierInspected") & "' >")
        '        Response.Write("</td>")

        '        ' Available Qty
        '        Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom'>")
        '        strValue = "<input type='text' id='txtAvailableQty' name='txtAvailableQty' " & _
        '           " value='" & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "0.####") & "' " & _
        '           " class='InputNoBorder " & IIf(blnSizeBreakUP, "AncHomePage", "questions") & "' " & _
        '           " " & IIf(intMode = 0 Or blnSizeBreakUP, " readonly ", " onchange='CalculateTotalAvailableQty(this)' ") & " " & _
        '           " " & IIf(blnSizeBreakUP, " onclick='javascript:OpenSizeBreakup(" & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & ", " & Chr(34) & intLoop & Chr(34) & ")' ", "") & " " & _
        '           " style='width: 100%;text-align:right; " & IIf(blnSizeBreakUP, "cursor:pointer;", "") & " " & _
        '               " " & IIf(dtItemHdr.Rows(intLoop).Item("AvailableQty") > (dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected")), "color:#ef5518", "") & "' " & _
        '           "/>"
        '        Response.Write(strValue)
        '        Response.Write("<input type='hidden' id='hdSizeBreakUP' name='hdSizeBreakUP' value='" & IIf(blnSizeBreakUP, "1", "0") & "' />")
        '        Response.Write("<input type='hidden' id='hdSizeWiseQty' name='hdSizeWiseQty' value='" & IIf(blnSizeBreakUP, strSizeWiseQty, "") & "' />")
        '        Response.Write("</td>")

        '        ' Sample Size Code
        '        Response.Write("<td width='1%' align='right' valign='middle' class='BorderBottom yellow'>")
        '        Response.Write("<input type='text' id='txtItemSampleSizeCodeDescr' name='txtItemSampleSizeCodeDescr' class='InputNoBorder questions yellow' readonly value='" & dtItemHdr.Rows(intLoop).Item("SampleSizeDescr") & "' style='width:20px;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") <> 1, "visibility:hidden", "") & "' />")
        '        Response.Write("<input type='hidden' id='hdItemSampleCodeID' name='hdItemSampleCodeID' value='" & dtItemHdr.Rows(intLoop).Item("SampleCodeID") & "' />")
        '        Response.Write("</td>")

        '        ' To Inspect Qty
        '        Response.Write("<td width='1%' align='right' valign='middle' class='BorderRight BorderBottom yellow'>")
        '        Response.Write("<input type='text' id='txtToInspectQty' name='txtToInspectQty' class='InputNoBorder questions yellow'  readonly value='" & Format(dtItemHdr.Rows(intLoop).Item("Allowedinspectionqty"), "0.####") & "' style='width: 50px;text-align:right' />")
        '        Response.Write("</td>")

        '        ' Inspected Qty
        '        Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom'>")
        '        Response.Write("<input type='text' id='txtInspectedQty' name='txtInspectedQty' class='InputNoBorder questions' " & IIf(intMode > 0 And dtHdr.Rows(0).Item("AutoFillQty") = 0, " ", "readonly") & " onchange='CalculateTotalInspectedQty(this)' value='" & Format(dtItemHdr.Rows(intLoop).Item("InspectedQty"), "0.####") & "' style='width: 100%;text-align:right;" & IIf(dtItemHdr.Rows(intLoop).Item("Allowedinspectionqty") > dtItemHdr.Rows(intLoop).Item("InspectedQty"), "Color:#ef5518'", "'") & " />")
        '        Response.Write("</td>")


        '        ' ------------- Cartons ---------------------------------------
        '        If intCartonColumn > 0 Then
        '            ' Cartons Packed
        '            Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom'>")
        '            Dim dblCarton As Double
        '            If Val(dtItemHdr.Rows(intLoop).Item("CartonsPacked")) = 0 Then
        '                If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("SampleRqstHdrlRowID")) And dtItemHdr.Rows(intLoop).Item("MstPackQty") <> 0 Then
        '                    dblCarton = Val(Val(dtItemHdr.Rows(intLoop).Item("OrderQty")) / Val(dtItemHdr.Rows(intLoop).Item("MstPackQty")))
        '                End If
        '            Else
        '                dblCarton = dtItemHdr.Rows(intLoop).Item("CartonsPacked")
        '            End If
        '            Response.Write("<input type='text' id='txtCartonsPacked' name='txtCartonsPacked' class='InputNoBorder questions' " & IIf(intMode > 0, " onchange='CalculateTotalCartonsPacked(this)' ", "readonly") & " value='" & Format(dblCarton, "##0.##") & "' style='width: 100%;text-align:right' />")
        '            dblCarton = 0
        '            Response.Write("</td>")

        '            ' To Inspect Cartons
        '            If intCartonColumn > 2 Then
        '                Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom yellow'>")
        '                Response.Write("<input type='text' id='txtToInspectCartons' name='txtToInspectCartons' class='InputNoBorder questions yellow' readonly value='" & dtItemHdr.Rows(intLoop).Item("AllowedCartonInspection") & "' style='width: 100%;text-align:right' />")
        '                Response.Write("</td>")
        '            End If

        '            ' Cartons Inspected
        '            Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom'>")
        '            Response.Write("<input type='text' id='txtCartonsInspected' name='txtCartonsInspected' class='InputNoBorder questions' " & IIf(intMode > 0 And (dtHdr.Rows(0).Item("AutoFillCarton") = 0 Or intCartonColumn < 3), "", "readonly") & " onchange='CalculateTotalCartonsInspected(this)' value='" & dtItemHdr.Rows(intLoop).Item("CartonsInspected") & "' style='width: 100%;text-align:right;" & IIf(dtItemHdr.Rows(intLoop).Item("AllowedCartonInspection") > dtItemHdr.Rows(intLoop).Item("CartonsInspected"), "Color:#ef5518", "") & "' />")
        '            Response.Write("</td>")
        '        End If
        '        ' -------------------------------------------------------------

        '        ' ------------- Defects ---------------------------------------
        '        If intDefectColumn > 0 Then
        '            ' Critical Defects
        '            Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom'>")
        '            Response.Write("<input type='text' id='txtAncCriticalDefect' name='txtAncCriticalDefect' readonly " _
        '               & " onclick='javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")' " _
        '               & " value='" & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefect"), "0") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "/" & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed"), "0"), "") & "' " _
        '               & " class='InputNoBorder AncHomePage' style='width: 100%;text-align:center;cursor:pointer;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1 And dtItemHdr.Rows(intLoop).Item("CriticalDefect") > dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed"), "Color:#ef5518", "") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemCriticalDefect' name='hdItemCriticalDefect' value='" & dtItemHdr.Rows(intLoop).Item("CriticalDefect") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemCriticalDefectsAllowed' name='hdItemCriticalDefectsAllowed' value='" & dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed") & "' />")
        '            ' Response.Write("<a href='javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")' class='AncHomePage'>" & dtItemHdr.Rows(intLoop).Item("CriticalDefect") & "</a>")
        '            Response.Write("</td>")

        '            ' Major Defects
        '            Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom'>")
        '            Response.Write("<input type='text' id='txtAncMajorDefect' name='txtAncMajorDefect' readonly " _
        '               & " onclick='javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")' " _
        '               & " value='" & Format(dtItemHdr.Rows(intLoop).Item("MajorDefect"), "0") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "/" & Format(dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed"), "0"), "") & "' " _
        '               & " class='InputNoBorder AncHomePage' style='width: 100%;text-align:center;cursor:pointer;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1 And dtItemHdr.Rows(intLoop).Item("MajorDefect") > dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed"), "Color:#ef5518", "") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemMajorDefect' name='hdItemMajorDefect' value='" & dtItemHdr.Rows(intLoop).Item("MajorDefect") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemMajorDefectsAllowed' name='hdItemMajorDefectsAllowed' value='" & dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed") & "' />")
        '            ' Response.Write("<a href=javascript:openSkuDefects('" & dtItemHdr.Rows(intLoop).Item("pRowId") & "','" & strpRowID & "'," & intLoop & ")  class='AncHomePage'>" & dtItemHdr.Rows(intLoop).Item("MajorDefect") & "</a>")
        '            Response.Write("</td>")

        '            ' Minor Defects
        '            Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom'>")
        '            Response.Write("<input type='text' id='txtAncMinorDefect' name='txtAncMinorDefect' readonly " _
        '               & " onclick='javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")' " _
        '               & " value='" & Format(dtItemHdr.Rows(intLoop).Item("MinorDefect"), "0") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "/" & Format(dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed"), "0"), "") & "' " _
        '               & " class='InputNoBorder AncHomePage' style='width: 100%;text-align:center;cursor:pointer;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1 And dtItemHdr.Rows(intLoop).Item("MinorDefect") > dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed"), "Color:#ef5518", "") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemMinorDefect' name='hdItemMinorDefect' value='" & dtItemHdr.Rows(intLoop).Item("MinorDefect") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemMinorDefectsAllowed' name='hdItemMinorDefectsAllowed' value='" & dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed") & "' />")
        '            ' Response.Write("<a href=javascript:openSkuDefects('" & dtItemHdr.Rows(intLoop).Item("pRowId") & "','" & strpRowID & "'," & intLoop & ")  class='AncHomePage'>" & dtItemHdr.Rows(intLoop).Item("MinorDefect") & "</a>")
        '            Response.Write("</td>")
        '        End If
        '        ' -------------------------------------------------------------

        '        ' Accepted Qty
        '        Response.Write("<td align='right' valign='middle' class='BorderRight BorderBottom'>")
        '        strValue = "<input type='text' id='txtAcceptedQty' name='txtAcceptedQty' " & _
        '            " value='" & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "0.####") & "' onchange='CalculateTotalAcceptedQty(this)' " & _
        '            " class='InputNoBorder " & IIf(blnSizeBreakUP, "AncHomePage", "questions") & "' " & _
        '            " " & IIf(intMode = 0 Or blnSizeBreakUP Or dtHdr.Rows(0).Item("AutoFillAcceptedQty") > 0, " readonly ", "") & " " & _
        '            " " & IIf(blnSizeBreakUP, " onclick='javascript:OpenSizeBreakup(" & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")) & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & ", " & Chr(34) & intLoop & Chr(34) & ")' ", "") & " " & _
        '            " style='width: 100%;text-align:right; " & IIf(blnSizeBreakUP, "cursor:pointer;", "") & " " & _
        '                " " & IIf(dtItemHdr.Rows(intLoop).Item("AcceptedQty") > (dtItemHdr.Rows(intLoop).Item("AvailableQty")), "color:#ef5518", "") & "' " & _
        '            "/>"
        '        Response.Write(strValue)
        '        Response.Write("</td>")

        '        ' Further Inspection Reqd
        '        Response.Write("<td align='center' valign='middle' class='BorderRight BorderBottom'>&nbsp;")
        '        Response.Write("<input type='hidden' id='hdFurtherInspectionReqd' name='hdFurtherInspectionReqd' value='" & dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") & "' />")
        '        Response.Write("<input type=checkbox id=chkFurtherInspectionReqd name=chkFurtherInspectionReqd " & IIf(intMode > 0, " ", " disabled ") & " " & IIf(dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") > 0, " checked ", "") & " value='1' onclick='SetFurtherInspectionReqd(" & intLoop & ")'>")
        '        Response.Write("&nbsp;</td>")

        '        ' Remove Columns
        '        Response.Write("<td align='center' valign='middle' class='BorderRightSilver BorderBottom'>&nbsp;")
        '        If intMode > 0 Then Response.Write("<input type=checkbox id=chkRemovePOItem name=chkRemovePOItem " & IIf(dtItemHdr.Rows(intLoop).Item("RemoveFlag") > 0, " checked ", "") & " value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'>")
        '        Response.Write("&nbsp;</td>")

        '        Response.Write("</tr>")

        '        If blnSizeBreakUP Then
        '            Response.Write("<tr id='trSzRow" & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & "' style='display: none'>")
        '            Response.Write("<td colspan='" & intTotalColumn & "' align='center' valign='middle' class='BorderLeftSilver BorderRightSilver BorderBottom'>")
        '            Response.Write("Size Break-up: " & strSizeWiseQty)
        '            Response.Write("<input type='button' name='btnCloseSz" & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & "' " & _
        '                " id='btnCloseSz" & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & "' " & _
        '                " onclick='javascript:CloseSizeBreakup(" & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ")' " & _
        '                " value='Close' class=InputBorder' />")
        '            Response.Write("&nbsp;</td>")
        '            Response.Write("</tr>")
        '        End If


        '        strLastPONo = strPONo
        '    Next
        '    ' ===================================================================================================

        '    ' ---- Footer -------------------------------------------------
        '    If dtItemHdr.Rows.Count > 0 Then
        '        Response.Write("<tr>")
        '        Response.Write("<td colspan='8' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>Summary:&nbsp;&nbsp;&nbsp;</td>")
        '        Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtTotalAvailableQty' name='txtTotalAvailableQty' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AvailableQty"), "0.####") & "' style='width:100%;text-align:right' />")
        '        Response.Write("</td>")

        '        Response.Write("<td width='1%' class='silver Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtSampleSizeCodeDescr' name='txtSampleSizeCodeDescr' class='InputNoBorder silver questions XXSmall Bold' readonly value='" & dtHdr.Rows(0).Item("SampleSizeDescr") & "' style='width:20px;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden", "") & "' />")
        '        Response.Write("<input type='hidden' id='hdSampleCodeID' name='hdSampleCodeID' value='" & dtHdr.Rows(0).Item("SampleCodeID") & "' />")
        '        Response.Write("</td>")
        '        Response.Write("<td width='1%' class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtSampleSizeCodeQty' name='txtSampleSizeCodeQty' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AllowedInspectionQty"), "0.####") & "' style='width:50px;text-align:right' onChange='javascript:CalculateToInspectQty()' />")
        '        Response.Write("</td>")

        '        Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtTotalInspectedQty' name='txtTotalInspectedQty' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("InspectedQty"), "0.####") & "' style='width:100%;text-align:right' />")
        '        Response.Write("</td>")

        '        ' ------------- Cartons ---------------------------------------
        '        If intCartonColumn > 0 Then
        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalCartonsPacked' name='txtTotalCartonsPacked' class='InputNoBorder silver questions XXSmall Bold' " & IIf(intMode > 0, " onchange='checkInteger(this,0)' ", " readOnly ") & " value='" & Format(dtHdr.Rows(0).Item("CartonsPacked"), "0") & "' style='width:100%;text-align:right' />")
        '            Response.Write("</td>")

        '            If intCartonColumn > 2 Then
        '                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '                Response.Write("<input type='text' id='txtTotalToInspectCartons' name='txtTotalToInspectCartons' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AllowedCartonInspection"), "0") & "' style='width:100%;text-align:right' />")
        '                Response.Write("</td>")
        '            End If

        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalInspectedCartons' name='txtTotalInspectedCartons' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("CartonsInspected"), "0") & "' style='width:100%;text-align:right' />")
        '            Response.Write("</td>")
        '        End If
        '        ' -------------------------------------------------------------

        '        ' ------------- Defects ---------------------------------------
        '        If intDefectColumn > 0 Then
        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalCritical' name='txtTotalCritical' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("CriticalDefect"), "0") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed"), "Color:#ef5518;", "") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '            Response.Write("</td>")

        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalMajor' name='txtTotalMajor' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("MajorDefect"), "0") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed"), "Color:#ef5518;", "") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '            Response.Write("</td>")

        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalMinor' name='txtTotalMinor' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("MinorDefect"), "0") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed"), "Color:#ef5518;", "") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '            Response.Write("</td>")
        '        End If
        '        ' -------------------------------------------------------------

        '        Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtTotalAcceptedQty' name='txtTotalAcceptedQty' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AcceptedQty"), "0.####") & "' style='width:100%;text-align:right' />")
        '        Response.Write("</td>")

        '        Response.Write("<td colspan='2' class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >")
        '        Response.Write("&nbsp;")
        '        Response.Write("</td>")


        '        Response.Write("</tr>")
        '    End If
        '    ' -------------------------------------------------------------

        '    ' ------------- Legends ---------------------------------------
        '    Response.Write("<tr>")
        '    Response.Write("<td  colspan='" & intTotalColumn & "' nowrap align='left' class='BorderTopSilver'>")
        '    Response.Write("&nbsp;<span style='Font-Family: Wingdings; Font-Size: x-small'>1</span>&nbsp;<span class='questions'>Open;</span>&nbsp;")
        '    Response.Write("&nbsp;<span style='Font-Family: Wingdings; Font-Size: x-small'>" & Chr(251) & "</span>&nbsp;<span class='questions'>Cancel</span>&nbsp; ")
        '    Response.Write("&nbsp;<span style='Font-Family: Wingdings; Font-Size: x-small'>0</span>&nbsp;<span class='questions'>Closed</span>&nbsp; ")
        '    Response.Write("</td>")
        '    Response.Write("</tr>")
        '    ' -------------------------------------------------------------

        '    'Response.Write("<tr><td colspan='" & intTotalColumn & "' class='NinePX'>&nbsp;</td></tr>")
        '    Response.Write("</table>")

        'End Sub
        'Public Sub DisplayPOItemDetailsV1()
        '    If Trim(dtHdr.Rows(0).Item("pRowId")) = "" Then Exit Sub

        '    Dim intTotalColumn, intCartonColumn, intDefectColumn As Integer

        '    intCartonColumn = 0 : intDefectColumn = 0
        '    If blnShowCartons Then intCartonColumn = 2 + IIf(int2InspectCartons = 9, 0, 1)
        '    If blnShowDefects Then intDefectColumn = 3
        '    intTotalColumn = 12 + intCartonColumn + intDefectColumn

        '    ' ========= PO Item Details ======================================================================
        '    Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

        '    ' ---- Title --------------------------------------------------
        '    Response.Write("<tr class='silver' height='24'>")
        '    Response.Write("<td nowrap align='left' class='BorderLeftSilver BorderTopSilver BorderBottomWhite questions Bold SmallCaps' colspan='" & (intTotalColumn - 1) & "'>&nbsp;PO Details&nbsp;</td>")
        '    Response.Write("<td nowrap align='right' class='BorderRightSilver BorderTopSilver BorderBottomWhite' valign='middle'>&nbsp;")
        '    If intMode > 0 Then
        '        Response.Write("<input id='btnAddPODetails' name='btnAddPODetails' class='InputTopButton AncHomePage' type='button' value='Add' onclick=javascript:OpenPOItemHelp() />")
        '    End If
        '    Response.Write("&nbsp;")
        '    Response.Write("</td>")
        '    Response.Write("</tr>")
        '    ' -------------------------------------------------------------

        '    ' ---- Column Heading -----------------------------------------
        '    ' Row 1
        '    Response.Write("<tr height='22'>")
        '    Response.Write("<td nowrap colspan='4' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderBottomWhite Bold XXSmall'>Purchase Order Details</td>")
        '    Response.Write("<td nowrap colspan='5' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Item Details</td>")
        '    If intCartonColumn > 0 Then Response.Write("<td nowrap colspan='" & intCartonColumn & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Carton Details</td>")
        '    If intDefectColumn > 0 Then Response.Write("<td nowrap colspan='" & intDefectColumn & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Defective Pieces</td>")
        '    Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Accepted<br />Quantity</td>")
        '    Response.Write("<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Further<br />Inspection<br />Required<br />for Balance<br />Quantity")
        '    If intMode > 0 And dtItemHdr.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAllFurtherInspectionReqd' value='1' onclick='checkAllFurtherInspectionReqd(this.checked)' />")
        '    Response.Write("</td>")
        '    Response.Write("<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Remove")
        '    If intMode > 0 And dtItemHdr.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemovePOItem, this.checked)'>")
        '    Response.Write("</td>")
        '    Response.Write("</tr>")

        '    ' Row 2
        '    Response.Write("<tr height='22'>")
        '    Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>PO<br />No.</td>")
        '    Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>Item<br />Reference</td>")
        '    Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>Target<br />Date</td>")
        '    Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>")
        '    Response.Write("Order<br />Qty<br /><IMG style='CURSOR: pointer' onclick='javascript:CopyPOQty()' alt='Copy PO Qty to Available Qty' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/redo.gif' name='imgCopy' TabIndex='83'>")
        '    Response.Write("</td>")
        '    Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Inspected<br />Till Date</td>")
        '    Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Available<br />Quantity</td>")
        '    Response.Write("<td nowrap colspan='2' rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>To Inspect<br />Quantity</td>")
        '    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Inspected<br />Quantity</td>")
        '    If intCartonColumn > 0 Then
        '        Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Cartons<br />Packed</td>")
        '        If intCartonColumn > 2 Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>To Inspect<br />Cartons</td>")
        '        Response.Write("<td nowrap rowspan='" & IIf(intCartonColumn > 2, 1, 2) & "' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Cartons<br />Inspected</td>")
        '    End If
        '    If intDefectColumn > 0 Then
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Critical</td>")
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Major</td>")
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Minor</td>")
        '    End If
        '    Response.Write("</tr>")

        '    ' Row 3
        '    Response.Write("<tr height='22'>")
        '    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '    Response.Write("<input type='checkbox' id='chkAutoFillQty' name='chkAutoFillQty' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillQty") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, document.Form1.txtInspectedQty, document.Form1.txtToInspectQty, 0)' />")
        '    Response.Write("</td>")

        '    If intCartonColumn > 2 Then
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '        Response.Write("<input type='checkbox' id='chkAutoFillCarton' name='chkAutoFillCarton' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillCarton") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, document.Form1.txtCartonsInspected, document.Form1.txtToInspectCartons, 1)' />")
        '        Response.Write("</td>")
        '    End If

        '    If intDefectColumn > 0 Then
        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '        Response.Write("<input type='text' id='txtCriticalDefectsAllowed' name='txtCriticalDefectsAllowed' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("CritialDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '        Response.Write("</td>")

        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '        Response.Write("<input type='text' id='txtMajorDefectsAllowed' name='txtMajorDefectsAllowed' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("MajorDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '        Response.Write("</td>")

        '        Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '        Response.Write("<input type='text' id='txtMinorDefectsAllowed' name='txtMinorDefectsAllowed' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & dtHdr.Rows(0).Item("MinorDefectsAllowed") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '        Response.Write("</td>")
        '    End If

        '    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>")
        '    Response.Write("<input type='checkbox' id='chkAutoFillAcceptedQty' name='chkAutoFillAcceptedQty' value=1 " & IIf(dtHdr.Rows(0).Item("AutoFillAcceptedQty") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, document.Form1.txtAcceptedQty, document.Form1.txtAvailableQty, 2)' />")
        '    Response.Write("</td>")

        '    Response.Write("</tr>")
        '    ' -------------------------------------------------------------

        '    ' ==== Details Band =================================================================================
        '    Dim blnSizeBreakUP As Boolean
        '    Dim strPONo, strItemRef, strLastPONo, strValue, strSizeWiseQty As String
        '    Dim POStatus, ItemStatus, strToolTip, strItemBody As String
        '    Dim intTargetFail, i As Integer
        '    Dim dr() As DataRow

        '    strPONo = "" : strLastPONo = "" : strValue = "" : intTargetFail = 0
        '    POStatus = "" : ItemStatus = "" : strToolTip = ""
        '    For intLoop = 0 To dtItemHdr.Rows.Count - 1
        '        ' -- Compute Size Break-up string -----------
        '        strSizeWiseQty = ""
        '        dr = dtSize.Select("QRPOItemDtlID = '" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'")
        '        For i = 0 To dr.Length - 1
        '            strSizeWiseQty &= IIf(Trim(strSizeWiseQty) = "", "", "|") _
        '                & dr(i).Item("SizeID") _
        '                & "~" & Format(dr(i).Item("AvailableQty"), "0.####") _
        '                & "~" & Format(dr(i).Item("AcceptedQty"), "0.####")
        '        Next
        '        blnSizeBreakUP = Trim(dtItemHdr.Rows(intLoop).Item("POSizeGroupID")) <> "" And Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")) <> ""
        '        ' -------------------------------------------

        '        ' PO No.
        '        POStatus = IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "65", "0", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "50", Chr(251), IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "20", "I", "1")))
        '        ItemStatus = IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "65", "0", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "50", Chr(251), IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "20", "I", "1")))
        '        strPONo = IIf(Trim(dtItemHdr.Rows(intLoop).Item("PONO")) <> "", Trim(dtItemHdr.Rows(intLoop).Item("PONO")), Trim(dtItemHdr.Rows(intLoop).Item("IIPONO")))
        '        strItemRef = IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
        '        If Trim(strItemRef) = "" Then strItemRef = FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)

        '        ' ------ Build Tooltip Text --------------------------------------------------
        '        strItemBody = ""
        '        If Trim(dtItemHdr.Rows(intLoop).Item("PONO")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "76~31~16", "76~21~16"))) & " No.:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("PONO")), "'", "&#039;") & "<br />"
        '        strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtItemHdr.Rows(intLoop).Item("IIPONO")) & "<br />"
        '        strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("POID")), 3) & "<br />"
        '        If Val(dtItemHdr.Rows(intLoop).Item("POType")) < 50 And Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
        '        If (Val(dtItemHdr.Rows(intLoop).Item("POType")) < 20 Or Val(dtItemHdr.Rows(intLoop).Item("POType")) > 30) And Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>Vendor Ref:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
        '        strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)), "'", "&#039;")
        '        If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemBody &= " (" & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")), "'", "&#039;") & ")"
        '        strItemBody &= "<br /><br />"

        '        If dtItemHdr.Rows(intLoop).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtItemHdr.Rows(intLoop).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
        '        If Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")) & "<br />"
        '        If dtItemHdr.Rows(intLoop).Item("POStatus") > 0 Then
        '            strItemBody &= "<span class=ErrorMessage>" _
        '            & "<b>PO is " & IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "50", "Cancelled", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
        '        End If
        '        If dtItemHdr.Rows(intLoop).Item("ItemStatus") > 0 Then
        '            strItemBody &= "<span class=ErrorMessage>" _
        '            & "<b>Item is " & IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "50", "Cancelled", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
        '        End If
        '        strItemBody &= "<br />"

        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("EndDt")) Then strItemBody &= "<b>TnA End Date:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt"), intDtFormat, True, False) & "<br />"
        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) Then
        '            strItemBody &= "<span class=ErrorMessage>" _
        '            & "<b>" & FrontObject.ConvertInt2String(dtItemHdr.Rows(intLoop).Item("NoOfExtension")) & " Extention:</b> " _
        '            & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, False) _
        '            & "</span><br />"
        '        End If
        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>ETD:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<br />"
        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt")) Then
        '            strItemBody &= "<span " & IIf(IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>Conf. Delivery:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
        '        End If
        '        If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>Ex-Factory:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "<br />"


        '        strToolTip = ""
        '        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
        '            strToolTip = "title='header=[" & Replace(strPONo, "'", "&#039;") & "&nbsp;-&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" & "] " _
        '                & "body=[<span>" & strItemBody & "</span>]'"
        '        End If
        '        ' ----------------------------------------------------------------------------

        '        Response.Write("<tr>")

        '        Response.Write("<td " & strToolTip & " class='BorderLeftSilver BorderRight BorderBottom yellow' align='left' valign='top'>")
        '        If strLastPONo <> strPONo Then
        '            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='" & IIf(POStatus = "1", "questions", "ErrorMessage") & "'>" & strPONo & "</a>")
        '            Response.Write("&nbsp;<span style='Font-Family: Wingdings; Font-Size: xx-small' >" & POStatus & "</span>&nbsp;")
        '        End If
        '        Response.Write("<input type='hidden' name='hdItemRowID' id='hdItemRowID' value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "' />")
        '        Response.Write("<input type='hidden' name='hdItemPONo' id='hdItemPONo' value='" & strPONo & "' />")
        '        Response.Write("<input type='hidden' name='hdMRName' id='hdMRName' value='" & Replace(dtItemHdr.Rows(intLoop).Item("MRName"), "'", "&#39;") & "' />")
        '        Response.Write("&nbsp;</td>")

        '        ' Item Reference
        '        strValue = IIf(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "", Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2))
        '        If Trim(dtItemHdr.Rows(intLoop).Item("SetItemID")) = "" Or Trim(dtItemHdr.Rows(intLoop).Item("SetItemID")) <> Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) Then
        '            strValue &= " (" & FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2) & ")"
        '        End If
        '        Response.Write("<td " & strToolTip & " nowrap class='BorderRight BorderBottom yellow' align='left' valign='top'>")
        '        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='" & IIf(ItemStatus = "1", "questions", "ErrorMessage") & "'>")
        '        Response.Write(strValue)
        '        Response.Write("<input type='hidden' name='hdItemRefNo' id='hdItemRefNo' value='" & strValue & "' />")

        '        strValue = ""
        '        If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strValue &= Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
        '        If Not blnSizeBreakUP Then strValue &= IIf(Trim(strValue) = "" Or Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr")) = "", "", ", ") & Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr"))
        '        If Trim(strValue) <> "" Then Response.Write(" (" & strValue & ")")
        '        Response.Write("&nbsp;<span style='Font-Family: Wingdings; Font-Size: xx-small' >" & ItemStatus & "</span>&nbsp;")
        '        Response.Write("</a>&nbsp;</td>")

        '        ' Target Date
        '        If Not IsDBNull(dtItemHdr.Rows(0).Item("EstimatedDt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EstimatedDt"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ExFactory")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ConfirmDelDt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("DeliveryDt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("DeliveryDt"), intDtFormat, True, False)
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("BuyerPODt")) Then
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("BuyerPODt"), intDtFormat, True, False)
        '        Else
        '            strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ReciptDate"), intDtFormat, True, False)
        '        End If

        '        Response.Write("<td " & strToolTip & " nowrap class='BorderRight BorderBottom yellow' align='center' valign='middle'>")
        '        If Trim(dtItemHdr.Rows(intLoop).Item("POTnARowID")) = "" Then
        '            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
        '            intTargetFail = 0
        '        Else
        '            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POItemDtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302016000", "301016000") & Chr(34) & ")' class='" & IIf(dtItemHdr.Rows(intLoop).Item("TnANotDoneCount") > 0, "ErrorMessage", "questions") & "'>")
        '            intTargetFail = IIf(dtItemHdr.Rows(intLoop).Item("TnANotDoneCount") > 0, 1, 0)
        '        End If
        '        Response.Write(strValue)
        '        Response.Write("</a>")
        '        Response.Write("<input type='hidden' name='hdTarget' id='hdTarget' value='" & intTargetFail & "' />")
        '        Response.Write("<input type='hidden' name='hdPOStatus' id='hdPOStatus' value='" & IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") > 0, dtItemHdr.Rows(intLoop).Item("ItemStatus"), Val(dtItemHdr.Rows(intLoop).Item("POStatus"))) & "' />")
        '        Response.Write("<input type='hidden' name='hdTnAEndDt' id='hdTnAEndDt' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt"), intDtFormat) & "' />")
        '        Response.Write("&nbsp;</td>")

        '        ' Order Qty
        '        Response.Write("<td " & strToolTip & " class='BorderRight BorderBottom yellow' align='right' valign='middle'>")
        '        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
        '        Response.Write(Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "</a>")
        '        Response.Write("<input type='hidden' name='hdOrderQty' id = 'hdOrderQty' value='" & dtItemHdr.Rows(intLoop).Item("OrderQty") & "' >")
        '        Response.Write("</td>")

        '        ' Inspected-T-D
        '        Response.Write("<td class='BorderRight BorderBottom questions yellow' align='right' valign='middle'>")
        '        If dtItemHdr.Rows(intLoop).Item("OtherQualityReportCount") > 0 Then
        '            Response.Write("<a class='AncHomePage' href=javascript:CallForm('HIS','" & dtItemHdr.Rows(intLoop).Item("POItemDtlRowID") & "','" & dtHdr.Rows(0).Item("ActivityID") & "')>")
        '        End If
        '        Response.Write("" & Format(dtItemHdr.Rows(intLoop).Item("EarlierInspected"), "0.####") & "</a>")
        '        Response.Write("<input type='hidden' name='hdEarlierInspected' id = 'hdEarlierInspected' value='" & dtItemHdr.Rows(intLoop).Item("EarlierInspected") & "' >")
        '        Response.Write("</td>")

        '        ' Available Qty
        '        Response.Write("<td class='BorderRight BorderBottom' align='right' valign='middle'>")
        '        strValue = "<input type='text' id='txtAvailableQty' name='txtAvailableQty' " & _
        '           " value='" & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "0.####") & "' " & _
        '           " class='InputNoBorder " & IIf(blnSizeBreakUP, "AncHomePage", "questions") & "' " & _
        '           " " & IIf(intMode = 0 Or blnSizeBreakUP, " readonly ", " onchange='CalculateTotalAvailableQty(this)' ") & " " & _
        '           " " & IIf(blnSizeBreakUP, " onclick='javascript:OpenSizeBreakup(" & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & ", " & Chr(34) & intLoop & Chr(34) & ")' ", "") & " " & _
        '           " style='width: 100%;text-align:right; " & IIf(blnSizeBreakUP, "cursor:pointer;", "") & " " & _
        '               " " & IIf(dtItemHdr.Rows(intLoop).Item("AvailableQty") > (dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected")), "color:#ef5518", "") & "' " & _
        '           "/>"
        '        Response.Write(strValue)
        '        Response.Write("<input type='hidden' id='hdSizeBreakUP' name='hdSizeBreakUP' value='" & IIf(blnSizeBreakUP, "1", "0") & "' />")
        '        Response.Write("<input type='hidden' id='hdSizeWiseQty' name='hdSizeWiseQty' value='" & strSizeWiseQty & "' />")
        '        Response.Write("</td>")

        '        ' Sample Size Code
        '        Response.Write("<td width='1%' class='BorderBottom yellow' align='right' valign='middle'>")
        '        Response.Write("<input type='text' id='txtItemSampleSizeCodeDescr' name='txtItemSampleSizeCodeDescr' class='InputNoBorder questions yellow' readonly value='" & dtItemHdr.Rows(intLoop).Item("SampleSizeDescr") & "' style='width:20px;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") <> 1, "visibility:hidden", "") & "' />")
        '        Response.Write("<input type='hidden' id='hdItemSampleCodeID' name='hdItemSampleCodeID' value='" & dtItemHdr.Rows(intLoop).Item("SampleCodeID") & "' />")
        '        Response.Write("</td>")

        '        ' To Inspect Qty
        '        Response.Write("<td width='1%' class='BorderRight BorderBottom yellow' align='right' valign='middle'>")
        '        Response.Write("<input type='text' id='txtToInspectQty' name='txtToInspectQty' class='InputNoBorder questions yellow'  readonly value='" & Format(dtItemHdr.Rows(intLoop).Item("Allowedinspectionqty"), "0.####") & "' style='width: 50px;text-align:right' />")
        '        Response.Write("</td>")

        '        ' Inspected Qty
        '        Response.Write("<td class='BorderRight BorderBottom' align='right' valign='middle'>")
        '        Response.Write("<input type='text' id='txtInspectedQty' name='txtInspectedQty' class='InputNoBorder questions' " & IIf(intMode > 0 And dtHdr.Rows(0).Item("AutoFillQty") = 0, " ", "readonly") & " onchange='CalculateTotalInspectedQty(this)' value='" & Format(dtItemHdr.Rows(intLoop).Item("InspectedQty"), "0.####") & "' style='width: 100%;text-align:right;" & IIf(dtItemHdr.Rows(intLoop).Item("Allowedinspectionqty") > dtItemHdr.Rows(intLoop).Item("InspectedQty"), "Color:#ef5518'", "'") & " />")
        '        Response.Write("</td>")


        '        ' ------------- Cartons ---------------------------------------
        '        If intCartonColumn > 0 Then
        '            ' Cartons Packed
        '            Response.Write("<td class='BorderRight BorderBottom' align='right' valign='middle'>")
        '            Dim dblCarton As Double
        '            If Val(dtItemHdr.Rows(intLoop).Item("CartonsPacked")) = 0 Then
        '                If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("SampleRqstHdrlRowID")) And dtItemHdr.Rows(intLoop).Item("MstPackQty") <> 0 Then
        '                    dblCarton = Val(Val(dtItemHdr.Rows(intLoop).Item("OrderQty")) / Val(dtItemHdr.Rows(intLoop).Item("MstPackQty")))
        '                End If
        '            Else
        '                dblCarton = dtItemHdr.Rows(intLoop).Item("CartonsPacked")
        '            End If
        '            Response.Write("<input type='text' id='txtCartonsPacked' name='txtCartonsPacked' class='InputNoBorder questions' " & IIf(intMode > 0, " onchange='CalculateTotalCartonsPacked(this)' ", "readonly") & " value='" & Format(dblCarton, "##0.##") & "' style='width: 100%;text-align:right' />")
        '            dblCarton = 0
        '            Response.Write("</td>")

        '            ' To Inspect Cartons
        '            If intCartonColumn > 2 Then
        '                Response.Write("<td class='BorderRight BorderBottom yellow' align='right' valign='middle'>")
        '                Response.Write("<input type='text' id='txtToInspectCartons' name='txtToInspectCartons' class='InputNoBorder questions yellow' readonly value='" & dtItemHdr.Rows(intLoop).Item("AllowedCartonInspection") & "' style='width: 100%;text-align:right' />")
        '                Response.Write("</td>")
        '            End If

        '            ' Cartons Inspected
        '            Response.Write("<td class='BorderRight BorderBottom' align='right' valign='middle'>")
        '            Response.Write("<input type='text' id='txtCartonsInspected' name='txtCartonsInspected' class='InputNoBorder questions' " & IIf(intMode > 0 And (dtHdr.Rows(0).Item("AutoFillCarton") = 0 Or intCartonColumn < 3), "", "readonly") & " onchange='CalculateTotalCartonsInspected(this)' value='" & dtItemHdr.Rows(intLoop).Item("CartonsInspected") & "' style='width: 100%;text-align:right;" & IIf(dtItemHdr.Rows(intLoop).Item("AllowedCartonInspection") > dtItemHdr.Rows(intLoop).Item("CartonsInspected"), "Color:#ef5518", "") & "' />")
        '            Response.Write("</td>")
        '        End If
        '        ' -------------------------------------------------------------

        '        ' ------------- Defects ---------------------------------------
        '        If intDefectColumn > 0 Then
        '            ' Critical Defects
        '            Response.Write("<td class='BorderRight BorderBottom' align='right' valign='middle'>")
        '            Response.Write("<input type='text' id='txtAncCriticalDefect' name='txtAncCriticalDefect' readonly " _
        '               & " onclick='javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")' " _
        '               & " value='" & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefect"), "0") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "/" & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed"), "0"), "") & "' " _
        '               & " class='InputNoBorder AncHomePage' style='width: 100%;text-align:center;cursor:pointer;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1 And dtItemHdr.Rows(intLoop).Item("CriticalDefect") > dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed"), "Color:#ef5518", "") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemCriticalDefect' name='hdItemCriticalDefect' value='" & dtItemHdr.Rows(intLoop).Item("CriticalDefect") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemCriticalDefectsAllowed' name='hdItemCriticalDefectsAllowed' value='" & dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed") & "' />")
        '            ' Response.Write("<a href='javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")' class='AncHomePage'>" & dtItemHdr.Rows(intLoop).Item("CriticalDefect") & "</a>")
        '            Response.Write("</td>")

        '            ' Major Defects
        '            Response.Write("<td class='BorderRight BorderBottom' align='right' valign='middle'>")
        '            Response.Write("<input type='text' id='txtAncMajorDefect' name='txtAncMajorDefect' readonly " _
        '               & " onclick='javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")' " _
        '               & " value='" & Format(dtItemHdr.Rows(intLoop).Item("MajorDefect"), "0") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "/" & Format(dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed"), "0"), "") & "' " _
        '               & " class='InputNoBorder AncHomePage' style='width: 100%;text-align:center;cursor:pointer;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1 And dtItemHdr.Rows(intLoop).Item("MajorDefect") > dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed"), "Color:#ef5518", "") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemMajorDefect' name='hdItemMajorDefect' value='" & dtItemHdr.Rows(intLoop).Item("MajorDefect") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemMajorDefectsAllowed' name='hdItemMajorDefectsAllowed' value='" & dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed") & "' />")
        '            ' Response.Write("<a href=javascript:openSkuDefects('" & dtItemHdr.Rows(intLoop).Item("pRowId") & "','" & strpRowID & "'," & intLoop & ")  class='AncHomePage'>" & dtItemHdr.Rows(intLoop).Item("MajorDefect") & "</a>")
        '            Response.Write("</td>")

        '            ' Minor Defects
        '            Response.Write("<td class='BorderRight BorderBottom' align='right' valign='middle'>")
        '            Response.Write("<input type='text' id='txtAncMinorDefect' name='txtAncMinorDefect' readonly " _
        '               & " onclick='javascript:openSkuDefects(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("pRowId") & Chr(34) & ", " & Chr(34) & strpRowID & Chr(34) & "," & intLoop & ")' " _
        '               & " value='" & Format(dtItemHdr.Rows(intLoop).Item("MinorDefect"), "0") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "/" & Format(dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed"), "0"), "") & "' " _
        '               & " class='InputNoBorder AncHomePage' style='width: 100%;text-align:center;cursor:pointer;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1 And dtItemHdr.Rows(intLoop).Item("MinorDefect") > dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed"), "Color:#ef5518", "") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemMinorDefect' name='hdItemMinorDefect' value='" & dtItemHdr.Rows(intLoop).Item("MinorDefect") & "' />")
        '            Response.Write("<input type='hidden' id='hdItemMinorDefectsAllowed' name='hdItemMinorDefectsAllowed' value='" & dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed") & "' />")
        '            ' Response.Write("<a href=javascript:openSkuDefects('" & dtItemHdr.Rows(intLoop).Item("pRowId") & "','" & strpRowID & "'," & intLoop & ")  class='AncHomePage'>" & dtItemHdr.Rows(intLoop).Item("MinorDefect") & "</a>")
        '            Response.Write("</td>")
        '        End If
        '        ' -------------------------------------------------------------

        '        ' Accepted Qty
        '        Response.Write("<td class='BorderRight BorderBottom' align='right' valign='middle'>")
        '        strValue = "<input type='text' id='txtAcceptedQty' name='txtAcceptedQty' " & _
        '            " value='" & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "0.####") & "' onchange='CalculateTotalAcceptedQty(this)' " & _
        '            " class='InputNoBorder " & IIf(blnSizeBreakUP, "AncHomePage", "questions") & "' " & _
        '            " " & IIf(intMode = 0 Or blnSizeBreakUP Or dtHdr.Rows(0).Item("AutoFillAcceptedQty") > 0, " readonly ", "") & " " & _
        '            " " & IIf(blnSizeBreakUP, " onclick='javascript:OpenSizeBreakup(" & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")) & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & ", " & Chr(34) & intLoop & Chr(34) & ")' ", "") & " " & _
        '            " style='width: 100%;text-align:right; " & IIf(blnSizeBreakUP, "cursor:pointer;", "") & " " & _
        '                " " & IIf(dtItemHdr.Rows(intLoop).Item("AcceptedQty") > (dtItemHdr.Rows(intLoop).Item("AvailableQty")), "color:#ef5518", "") & "' " & _
        '            "/>"
        '        Response.Write(strValue)
        '        Response.Write("</td>")

        '        ' Further Inspection Reqd
        '        Response.Write("<td class='BorderRight BorderBottom' align='center' valign='middle' >&nbsp;")
        '        Response.Write("<input type='hidden' id='hdFurtherInspectionReqd' name='hdFurtherInspectionReqd' value='" & dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") & "' />")
        '        Response.Write("<input type=checkbox id=chkFurtherInspectionReqd name=chkFurtherInspectionReqd " & IIf(intMode > 0, " ", " disabled ") & " " & IIf(dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") > 0, " checked ", "") & " value='1' onclick='SetFurtherInspectionReqd(" & intLoop & ")'>")
        '        Response.Write("&nbsp;</td>")

        '        ' Remove Columns
        '        Response.Write("<td class='BorderRightSilver BorderBottom' align='center' valign='middle' >&nbsp;")
        '        If intMode > 0 Then Response.Write("<input type=checkbox id=chkRemovePOItem name=chkRemovePOItem " & IIf(dtItemHdr.Rows(intLoop).Item("RemoveFlag") > 0, " checked ", "") & " value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "'>")
        '        Response.Write("&nbsp;</td>")

        '        Response.Write("</tr>")
        '        strLastPONo = strPONo
        '    Next
        '    ' ===================================================================================================

        '    ' ---- Footer -------------------------------------------------
        '    If dtItemHdr.Rows.Count > 0 Then
        '        Response.Write("<tr>")
        '        Response.Write("<td class='silver BorderLeftSilver BorderRightWhite Bold XXSmall' align='center' valign='middle' colspan='5'>Summary:&nbsp;&nbsp;&nbsp;</td>")
        '        Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtTotalAvailableQty' name='txtTotalAvailableQty' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AvailableQty"), "0.####") & "' style='width:100%;text-align:right' />")
        '        Response.Write("</td>")

        '        Response.Write("<td width='1%' class='silver Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtSampleSizeCodeDescr' name='txtSampleSizeCodeDescr' class='InputNoBorder silver questions XXSmall Bold' readonly value='" & dtHdr.Rows(0).Item("SampleSizeDescr") & "' style='width:20px;text-align:center;" & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden", "") & "' />")
        '        Response.Write("<input type='hidden' id='hdSampleCodeID' name='hdSampleCodeID' value='" & dtHdr.Rows(0).Item("SampleCodeID") & "' />")
        '        Response.Write("</td>")
        '        Response.Write("<td width='1%' class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtSampleSizeCodeQty' name='txtSampleSizeCodeQty' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AllowedInspectionQty"), "0.####") & "' style='width:50px;text-align:right' onChange='javascript:CalculateToInspectQty()' />")
        '        Response.Write("</td>")

        '        Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtTotalInspectedQty' name='txtTotalInspectedQty' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("InspectedQty"), "0.####") & "' style='width:100%;text-align:right' />")
        '        Response.Write("</td>")

        '        ' ------------- Cartons ---------------------------------------
        '        If intCartonColumn > 0 Then
        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalCartonsPacked' name='txtTotalCartonsPacked' class='InputNoBorder silver questions XXSmall Bold' " & IIf(intMode > 0, " onchange='checkInteger(this,0)' ", " readOnly ") & " value='" & Format(dtHdr.Rows(0).Item("CartonsPacked"), "0") & "' style='width:100%;text-align:right' />")
        '            Response.Write("</td>")

        '            If intCartonColumn > 2 Then
        '                Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '                Response.Write("<input type='text' id='txtTotalToInspectCartons' name='txtTotalToInspectCartons' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AllowedCartonInspection"), "0") & "' style='width:100%;text-align:right' />")
        '                Response.Write("</td>")
        '            End If

        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalInspectedCartons' name='txtTotalInspectedCartons' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("CartonsInspected"), "0") & "' style='width:100%;text-align:right' />")
        '            Response.Write("</td>")
        '        End If
        '        ' -------------------------------------------------------------

        '        ' ------------- Defects ---------------------------------------
        '        If intDefectColumn > 0 Then
        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalCritical' name='txtTotalCritical' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("CriticalDefect"), "0") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed"), "Color:#ef5518;", "") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '            Response.Write("</td>")

        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalMajor' name='txtTotalMajor' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("MajorDefect"), "0") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed"), "Color:#ef5518;", "") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '            Response.Write("</td>")

        '            Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '            Response.Write("<input type='text' id='txtTotalMinor' name='txtTotalMinor' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("MinorDefect"), "0") & "' style='width:100%;text-align:center;" & IIf(dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed"), "Color:#ef5518;", "") & IIf(dtHdr.Rows(0).Item("AQLFormula") = 1, "visibility:hidden;", "") & "' />")
        '            Response.Write("</td>")
        '        End If
        '        ' -------------------------------------------------------------

        '        Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
        '        Response.Write("<input type='text' id='txtTotalAcceptedQty' name='txtTotalAcceptedQty' class='InputNoBorder silver questions XXSmall Bold' readonly  value='" & Format(dtHdr.Rows(0).Item("AcceptedQty"), "0.####") & "' style='width:100%;text-align:right' />")
        '        Response.Write("</td>")

        '        Response.Write("<td colspan='2' class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >")
        '        Response.Write("&nbsp;")
        '        Response.Write("</td>")


        '        Response.Write("</tr>")
        '    End If
        '    ' -------------------------------------------------------------

        '    ' ------------- Legends ---------------------------------------
        '    Response.Write("<tr>")
        '    Response.Write("<td  colspan='" & intTotalColumn & "' nowrap align='left' class='BorderTopSilver'>")
        '    Response.Write("&nbsp;<span style='Font-Family: Wingdings; Font-Size: x-small'>1</span>&nbsp;<span class='questions'>Open;</span>&nbsp;")
        '    Response.Write("&nbsp;<span style='Font-Family: Wingdings; Font-Size: x-small'>" & Chr(251) & "</span>&nbsp;<span class='questions'>Cancel</span>&nbsp; ")
        '    Response.Write("&nbsp;<span style='Font-Family: Wingdings; Font-Size: x-small'>0</span>&nbsp;<span class='questions'>Closed</span>&nbsp; ")
        '    Response.Write("</td>")
        '    Response.Write("</tr>")
        '    ' -------------------------------------------------------------

        '    'Response.Write("<tr><td colspan='" & intTotalColumn & "' class='NinePX'>&nbsp;</td></tr>")
        '    Response.Write("</table>")

        'End Sub
        'Private Function GetQRItemDetailsV2() As Boolean
        '    Dim intLoop As Integer
        '    Dim arrQRItemRowID(), arrSizeBreakUp(), arrAvailableQty(), arrAllowedInspectionQty(), arrInspectedQty(), arrAcceptedQty(), _
        '        arrFurtherInspectionReqd(), arrCartonsPacked(), arrAllowedCartonInspection(), arrCartonsInspected(), _
        '        arrItemSampleSizeCodeDescr(), arrItemSampleCodeID(), arrItemCriticalDefectsAllowed(), arrItemMajorDefectsAllowed(), arrItemMinorDefectsAllowed() As String
        '    Dim dr() As DataRow

        '    ' -- Get Field Values to Update -------------------------------------------------------
        '    arrQRItemRowID = Request.Form.GetValues("hdItemRowID")
        '    arrSizeBreakUp = Request.Form.GetValues("hdSizeWiseQty")
        '    arrAvailableQty = Request.Form.GetValues("txtAvailableQty")
        '    arrAllowedInspectionQty = Request.Form.GetValues("txtToInspectQty")
        '    arrInspectedQty = Request.Form.GetValues("txtInspectedQty")
        '    arrAcceptedQty = Request.Form.GetValues("txtAcceptedQty")
        '    arrFurtherInspectionReqd = Request.Form.GetValues("hdFurtherInspectionReqd")
        '    arrCartonsPacked = Request.Form.GetValues("txtCartonsPacked")
        '    arrAllowedCartonInspection = Request.Form.GetValues("txtToInspectCartons")
        '    arrCartonsInspected = Request.Form.GetValues("txtCartonsInspected")

        '    arrItemSampleSizeCodeDescr = Request.Form.GetValues("txtItemSampleSizeCodeDescr")
        '    arrItemSampleCodeID = Request.Form.GetValues("hdItemSampleCodeID")
        '    arrItemCriticalDefectsAllowed = Request.Form.GetValues("hdItemCriticalDefectsAllowed")
        '    arrItemMajorDefectsAllowed = Request.Form.GetValues("hdItemMajorDefectsAllowed")
        '    arrItemMinorDefectsAllowed = Request.Form.GetValues("hdItemMinorDefectsAllowed")


        '    If Not IsNothing(arrQRItemRowID) Then
        '        For intLoop = 0 To arrQRItemRowID.Length - 1
        '            dr = dtItemHdr.Select("pRowID = '" & arrQRItemRowID(intLoop) & "'")
        '            dr(0).Item("AvailableQty") = Val(arrAvailableQty(intLoop))
        '            dr(0).Item("AllowedInspectionQty") = Val(arrAllowedInspectionQty(intLoop))
        '            dr(0).Item("InspectedQty") = Val(arrInspectedQty(intLoop))
        '            dr(0).Item("AcceptedQty") = Val(arrAcceptedQty(intLoop))
        '            dr(0).Item("FurtherInspectionReqd") = Val(arrFurtherInspectionReqd(intLoop))

        '            If Not IsNothing(arrCartonsPacked) Then If arrCartonsPacked.Length > intLoop Then _
        '                dr(0).Item("CartonsPacked") = Val(arrCartonsPacked(intLoop))
        '            If Not IsNothing(arrAllowedCartonInspection) Then If arrAllowedCartonInspection.Length > intLoop Then _
        '                dr(0).Item("AllowedCartonInspection") = Val(arrAllowedCartonInspection(intLoop))
        '            If Not IsNothing(arrCartonsInspected) Then If arrCartonsInspected.Length > intLoop Then _
        '                dr(0).Item("CartonsInspected") = Val(arrCartonsInspected(intLoop))

        '            dr(0).Item("SampleSizeDescr") = Trim(arrItemSampleSizeCodeDescr(intLoop))
        '            dr(0).Item("SampleCodeID") = Trim(arrItemSampleCodeID(intLoop))
        '            If Not IsNothing(arrItemCriticalDefectsAllowed) Then If arrItemCriticalDefectsAllowed.Length > intLoop Then _
        '                dr(0).Item("CriticalDefectsAllowed") = Val(arrItemCriticalDefectsAllowed(intLoop))
        '            If Not IsNothing(arrItemMajorDefectsAllowed) Then If arrItemMajorDefectsAllowed.Length > intLoop Then _
        '                dr(0).Item("MajorDefectsAllowed") = Val(arrItemMajorDefectsAllowed(intLoop))
        '            If Not IsNothing(arrItemMinorDefectsAllowed) Then If arrItemMinorDefectsAllowed.Length > intLoop Then _
        '                dr(0).Item("MinorDefectsAllowed") = Val(arrItemMinorDefectsAllowed(intLoop))

        '            dr(0).Item("RemoveFlag") = 0
        '            dr(0).Item("recDirty") = 1
        '            GetQRItemDetailsV2 = True
        '            If GetSizeDetailsV2(Trim(arrQRItemRowID(intLoop)), Trim(arrSizeBreakUp(intLoop))) Then GetQRItemDetailsV2 = True
        '        Next
        '    End If
        '    ' -------------------------------------------------------------------------------------

        '    ' ---- Get Checkboxs to remove --------------------------------------------------------
        '    arrQRItemRowID = Request.Form.GetValues("chkRemovePOItem")
        '    If Not IsNothing(arrQRItemRowID) Then
        '        For intLoop = 0 To arrQRItemRowID.Length - 1
        '            dr = dtItemHdr.Select("pRowID = '" & arrQRItemRowID(intLoop) & "'")
        '            dr(0).Item("RemoveFlag") = 1
        '            dr(0).Item("recDirty") = 1
        '            GetQRItemDetailsV2 = True
        '        Next
        '    End If
        '    ' -------------------------------------------------------------------------------------
        'End Function
        'Private Function GetSizeDetailsV2(ByVal strQRPODtlID As String, ByVal strSizeString As String) As Boolean
        '    Dim intCount As Integer
        '    Dim arrParamString(), arrRow() As String
        '    Dim drDetail(), drNew As DataRow

        '    arrParamString = Split(strSizeString, "|")
        '    If IsNothing(arrParamString) Then Exit Function

        '    For intCount = 0 To arrParamString.Length - 1
        '        arrRow = Split(arrParamString(intCount), "~")
        '        If arrRow.Length < 3 Then ReDim Preserve arrRow(2)
        '        drDetail = dtSize.Select("QRPOItemDtlID = '" & Trim(strQRPODtlID) & "' And SizeID = '" & Trim(arrRow(0)) & "'")

        '        If drDetail.Length < 1 Then
        '            drNew = dtSize.NewRow()
        '            drNew.Item("QRPOItemDtlID") = Trim(strQRPODtlID)
        '            drNew.Item("SizeID") = Trim(arrRow(0))
        '            drNew.Item("AvailableQty") = Val(arrRow(1))
        '            drNew.Item("AcceptedQty") = Val(arrRow(2))
        '            dtSize.Rows.Add(drNew)
        '            GetSizeDetailsV2 = True
        '        Else
        '            If drDetail(0).Item("AvailableQty") <> Val(arrRow(1)) _
        '                     Or drDetail(0).Item("AcceptedQty") <> Val(arrRow(2)) Then

        '                drDetail(0).Item("AvailableQty") = Val(arrRow(1))
        '                drDetail(0).Item("AcceptedQty") = Val(arrRow(2))
        '                GetSizeDetailsV2 = True
        '            End If
        '        End If
        '    Next
        'End Function
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_QRInspectionComments() As String

            Dim iLoop As Integer
            Dim strSomeScript, strValueID, strValueDescr As String

            strSomeScript = ""
            '' ---------- Initialize Grid ------------------------------------------------------------------
            strSomeScript &= "QRInspectionComments_setVars(" & intMode & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtQRComment.Rows.Count - 1
                strValueID = IIf(Trim(dtQRComment.Rows(iLoop).Item("pRowID")) = "", "New" & iLoop, Trim(dtQRComment.Rows(iLoop).Item("pRowID")))
                strValueDescr = Replace(Replace(Replace(Trim(dtQRComment.Rows(iLoop).Item("Comments")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                    & "|" & Val(dtQRComment.Rows(iLoop).Item("RemoveFlag"))
                strSomeScript &= "QRInspectionComments_addItem('" & strValueDescr & "', '" & strValueID & "');" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add a Default Row ----------------------------------------------------------------
            If dtQRComment.Rows.Count < 1 Then strSomeScript &= "QRInspectionComments_AddComments(0);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "QRInspectionComments_SetIndex(QRInspectionComments_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder


            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InspectionEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('INSPECTIONENTRY', InspectionEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- QR Inspection Comments ------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QRInspectionCommentsHTC_JS", "Scripts/InspectionEntryComments.js")
            sbScript.Append(BuildClientSideScript_QRInspectionComments())
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
