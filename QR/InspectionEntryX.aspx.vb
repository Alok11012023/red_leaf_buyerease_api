Namespace BuyerEaseBH

    Partial Class InspectionEntryX
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public dtHdr, dtItemHdr, dtQRItemHdr0, dtQRComment, dtFormConfig As DataTable

        Public strOptionID, strpRowID, strQry, strAuditLog, strRemoveStatus, strQRStatus As String
        Public intMode, intCloseMe, intDtFormat, intExShowNoShow, intLoop, intOpenWindow, intInspectionMode, iRule_POTnATargetDate As Integer
        Public blnRefresh, IsPOApprovalEnabled As Boolean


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
            Ajax.Utility.RegisterTypeForAjax(GetType(InspectionEntryX))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intOpenWindow = Val(Request("OpenAdd"))

            If Not Page.IsPostBack Then
                strQry = ""
                If Val(FrontObject.RetrieveInfo("QRFeedbackhdr", "pRowID = '" & Trim(strpRowID) & "'", "ISNULL(InspectionVersion,0)")) > 0 Then
                    strQry = "InspectionReportEntry.aspx"
                Else
                    If Trim(strpRowID) = "" Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                    intLoop = Val(FrontObject.RetrieveInfo("QRFeedbackhdr", "pRowID = '" & Trim(strpRowID) & "'", "ISNULL(InspectionMode,0)"))

                    strQry = IIf(intLoop < 1, "InspectionEntry.aspx", IIf(intLoop > 1, "InspectionReportEntry.aspx", ""))
                End If
                If Trim(strQry) <> "" Then Response.Redirect(Request.RawUrl.Replace("InspectionEntryX.aspx", strQry))
            End If

            If Trim(Request("hdRowID")) <> "" Then strpRowID = Trim(Request("hdRowID"))
            If Val(Request("hdOpenWindow")) > 0 Then intOpenWindow = Val(Request("hdOpenWindow"))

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
            'BuildDocMenu()
            ' ------------------------------------------------------------------
            Me.Title = "Inspection Report (No." & FrontObject.removeZeros(strpRowID, 3) & ")"
            tdTopHeader.InnerText = Me.Title
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the Inspection No. " & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & "')")
            btnPrint.Attributes.Add("onclick", "jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & ",0," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & strpRowID & Chr(34) & "," & Chr(34) & "INSPX" & Chr(34) & "," & Chr(34) & "INSPXREP_JnJ" & Chr(34) & ")")
            btnPdf.Attributes.Add("onclick", "jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & ",3," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & strpRowID & Chr(34) & "," & Chr(34) & "INSPX" & Chr(34) & "," & Chr(34) & "INSPXREP_JnJ" & Chr(34) & ")")

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("INSPREPORTX")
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

            ' ======== Load Header =========================================================================
            ' -------- Build Query ---------------------------------------------
            strQry = " Select QRHdr.pRowID, QRHdr.POType, QRHdr.InspectionMode, QRHdr.ActivityID, " & _
                "  QRHdr.DefectListType, QRHdr.InspectionDt, QRHdr.RecApproveDt, QRHdr.RecApproveUser, " & _
                " QRHdr.AQLFormula, QRHdr.AutoFillQty, QRHdr.AutoFillAcceptedQty, QRHdr.AutoFillCarton, " & _
                " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(QRHdr.CompanyID,'') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, QRHdr.VendorContact, " & _
                " ISNULL(QRHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR, " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector, " & _
                " ISNULL(gActivity.MainDescr,'') As Activity, " & _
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
                " CONVERT(VARCHAR(100),'') As PONo, CONVERT(VARCHAR(MAX),'') As BuyerPONo, CONVERT(VARCHAR(10),'') As POID, CONVERT(int,0) As POStatus " & _
                " " & _
                " From QRFeedbackhdr QRHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Left Join AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId AND gActivity.GenId = '045' AND gActivity.LocID = 'SYS' " & _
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

            ' -- Load Inspection Report Comments -------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select pRowID, Comments, 0 As RemoveFlag " & _
                " From QRFeedbackComments " & _
                " Where QRHdrID = '" & strpRowID & "' Order by pRowID "
            ' ------------------------------------------------- -----------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            dtQRComment = DataSet.Tables(1)
            If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
            ' ==============================================================================================

            ' ======== Initilize Header Values =============================================================
            intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))
            strQRStatus = Trim(dtHdr.Rows(0).Item("Status"))
            ' ----- PO Details --------------------------------
            If intInspectionMode = 1 Then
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
            ' -------------------------------------------------

            ' ----- Audit Log ---------------------------------
            strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            ' -------------------------------------------------

            ' ---- Set Mode ----------------------------------------------------
            If InStr("--20--40--45--50--60--62--65--", Trim(dtHdr.Rows(0).Item("Status"))) > 0 _
                    Or Val(dtHdr.Rows(0).Item("TeamMode")) > 0 _
                    Or Val(dtHdr.Rows(0).Item("POStatus")) <> IIf(IsPOApprovalEnabled, 70, 0) Then       ' Accepted, Rejected
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If
            ' ------------------------------------------------------------------

            ' ----- Load & Set Combo -------------------------------------------
            If Not IsPostBack Then
                FrontObject.FillInspectionLevel(cboInspectionLvl)
                FrontObject.FillInspectionLevel(cboQLMajor, "QL")
                FrontObject.FillInspectionLevel(cboQLMinor, "QL")
                FrontObject.FillSysData(cboStatus, "36")
                FrontObject.FillGenDef(cboPOQAStatus, "360", "", "", "[Not Selected]", "pGenRowID")
                FrontObject.FillGenDef(cboTypeInspection, "505", "", "", "", "pGenRowID")
                FrontObject.FillGenDef(cboInspetionPlan, "510", "", "", "[Not Selected]", "pGenRowID")
                FrontObject.FillGenDef(cboSamplePlan, "515", "", "", "[Not Selected]", "pGenRowID")

                FrontObject.FindDropDown(cboInspectionLvl, dtHdr.Rows(0).Item("InspectionLevelID"))
                FrontObject.FindDropDown(cboQLMajor, dtHdr.Rows(0).Item("QLMajorID"))
                FrontObject.FindDropDown(cboQLMinor, dtHdr.Rows(0).Item("QLMinorID"))
                FrontObject.FindDropDown(cboStatus, dtHdr.Rows(0).Item("Status"))
                FrontObject.FindDropDown(cboPOQAStatus, dtHdr.Rows(0).Item("POQAStatusID"))
                FrontObject.FindDropDown(cboTypeInspection, dtHdr.Rows(0).Item("TypeofInspection"))
                FrontObject.FindDropDown(cboInspetionPlan, dtHdr.Rows(0).Item("InspectionPlan"))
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
            ' ==============================================================================================

            ' ======== Load Item Details ===================================================================
            If intInspectionMode > 0 Then
                LoadSubData_Mode1()
                'Else : LoadSubData_Mode2()
            End If
            ' ==============================================================================================

            ' -------- Set Objects ---------------------------------------------
            cboInspectionLvl.Enabled = intMode > 0 And cboInspectionLvl.Items.Count > 1
            cboQLMajor.Enabled = intMode > 0 And cboQLMajor.Items.Count > 1
            cboQLMinor.Enabled = intMode > 0 And cboQLMinor.Items.Count > 1

            cboStatus.Enabled = intMode > 0 And cboStatus.Items.Count > 1 And Trim(strpRowID) <> ""
            cboPOQAStatus.Enabled = intMode > 0 And cboPOQAStatus.Items.Count > 1 And Trim(strpRowID) <> ""
            cboVendorAddress.Enabled = intMode > 0 And cboVendorAddress.Items.Count > 1 And Trim(strpRowID) <> ""
            cboInspectorId.Enabled = intMode > 0 And cboInspectorId.Items.Count > 1 And Trim(strpRowID) <> ""

            cboTypeInspection.Enabled = intMode > 0 And cboTypeInspection.Items.Count > 1 And Trim(strpRowID) <> ""
            cboInspetionPlan.Enabled = intMode > 0 And cboInspetionPlan.Items.Count > 1 And Trim(strpRowID) <> ""
            cboSamplePlan.Enabled = intMode > 0 And cboSamplePlan.Items.Count > 1 And Trim(strpRowID) <> ""

            btnSave.Visible = intMode > 0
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
            ' ------------------------------------------------------------------
            Return True
        End Function
        Private Sub LoadSubData_Mode1()
            ' -- Load Inspection Report PO Item Details ------------------------
            strQry = " SELECT QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrID, Hdr.POID, Dtl.POItemHdrID, QRItem.POItemDtlRowID, ISNULL(POTnA.pRowID,'') As POTnARowID, " & _
                "   ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, QRItem.FurtherInspectionReqd, " & _
                "   ISNULL(Dtl.ItemID,'') as ItemID,ISNULL(DtlItm.ItemNo,'') As ItemNo,  ISNULL(DtlItm.ItemDescr,'') As ItemDescr, " & _
                "   ISNULL(Dtl.ColorID,'')  as ColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                "   ISNULL(gdResult_Overall.MainDescr,'') As Overall_InspectionResult, " & _
                "   ISNULL(gdResult_PKG_App.MainDescr,'') As PKG_App_InspectionResult, " & _
                "   ISNULL(gdResult_PKG_Me.MainDescr,'') As PKG_Me_InspectionResult, " & _
                "   ISNULL(gdResult_Barcode.MainDescr,'') As Barcode_InspectionResult, " & _
                "   ISNULL(gdResult_OnSiteTest.MainDescr,'') As OnSiteTest_InspectionResult, " & _
                "   ISNULL(gdResult_WorkmanShip.MainDescr,'') As WorkmanShip_InspectionResult, " & _
                "   POItemStatus = dbo.fnPOItemStatus(PO.Status, Hdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                "   Dtl.EndDt, ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)) As LatestDelDt, " & _
                "   POTnA.EstimatedDt, ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt))) As ETD, " & _
                "   Hdr.Status as ItemStatus, ISNULL(Dtl.OrderQty,0) As OrderQty, QRItem.AvailableQty,QRItem.AcceptedQty, " & _
                "   ISNULL((Select SUM(Case " & _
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
                "   ISNULL(QRItem.AvailableQty,0) As AvailableQty, 0 As RemoveFlag, 0 As recDirty " & _
                " " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
                " INNER JOIN POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.POItemHdrID  " & _
                " INNER JOIN POHdr PO on PO.pRowID = Hdr.POID  " & _
                " LEFT Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID  " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                " LEFT JOIN QRPOItemDtl0 dtl0 On dtl0.QRHdrID = QRItem.QRHdrID  " & _
                "           AND ((dtl0.QRPOItemDtlID = QRItem.pRowID) " & _
                "               Or (dtl0.ItemID = Dtl.ItemID AND ISNULL(dtl0.ColorID,'') = ISNULL(Dtl.ColorID,'')))  " & _
                " LEFT JOIN GenMst gdResult_Overall On gdResult_Overall.GenID = '530' AND gdResult_Overall.pGenRowID = dtl0.Overall_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_PKG_App On gdResult_PKG_App.GenID = '530' AND gdResult_PKG_App.pGenRowID = dtl0.PKG_App_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_PKG_Me On gdResult_PKG_Me.GenID = '530' AND gdResult_PKG_Me.pGenRowID = dtl0.PKG_Me_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_Barcode On gdResult_Barcode.GenID = '530' AND gdResult_Barcode.pGenRowID = dtl0.Barcode_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_OnSiteTest On gdResult_OnSiteTest.GenID = '530' AND gdResult_OnSiteTest.pGenRowID = dtl0.OnSiteTest_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_WorkmanShip On gdResult_WorkmanShip.GenID = '530' AND gdResult_WorkmanShip.pGenRowID = dtl0.WorkmanShip_InspectionResultID " & _
                " WHERE QRItem.QRHdrID = '" & strpRowID & "' " & _
                " ORDER BY Hdr.CustomerItemRef, DtlItm.ItemNo, genClr.MainDescr "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtItemHdr = DataSet.Tables(0)
        End Sub
        Private Sub LoadSubData_Mode2()

            ' -- Load Inspection Report PO Item Details ------------------------
            strQry = " SELECT ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, " & _
                " ISNULL(Dtl.ItemID,'') as ItemID, ISNULL(DtlItm.ItemNo,'') As ItemNo," & _
                " ISNULL(Dtl.ColorID,'')  as ColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " SUM(ISNULL(Dtl.OrderQty,0)) As OrderQty, SUM(ISNULL(QRItem.AvailableQty,0)) As AvailableQty, " & _
                " SUM(ISNULL(QRItem.InspectedQty,0)) As InspectedQty, SUM(ISNULL(QRItem.AcceptedQty,0)) As AcceptedQty, " & _
                " SUM(ISNULL(QRItem.AllowedInspectionQty,0)) As AllowedInspectionQty " & _
                " " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
                " INNER JOIN POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.PoItemHdrID  " & _
                " INNER JOIN POHdr PO on PO.pRowID = Hdr.POID  " & _
                " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID  " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                " WHERE QRItem.QRHdrID = '" & strpRowID & "' " & _
                " GROUP BY Dtl.ItemID, Hdr.CustomerItemRef, DtlItm.ItemNo, Dtl.ColorID, genClr.MainDescr " & _
                " ORDER BY Hdr.CustomerItemRef, DtlItm.ItemNo, genClr.MainDescr "
            ' ------------------------------------------------------------------

            ' -- Load Inspection PO Item Details -------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " SELECT dtl0.QRHdrID, dtl0.ItemID, dtl0.ColorID, '' As PKG_App_Inspection_Status, " & _
                " '' As PKG_Me_Inspection_Status, '' As Barcodes_Inspection_Status, " & _
                " '' As OnSiteTest_InspectionResult, '' As WorkmanShip_Inspection_Status " & _
                " FROM QRPOItemDtl0 dtl0 " & _
                " WHERE dtl0.QRHdrID = '" & strpRowID & "' ORDER BY dtl0.pRowID "
            ' ------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtItemHdr = DataSet.Tables(0)
            dtQRItemHdr0 = DataSet.Tables(1)
        End Sub
#End Region

#Region " Display Data "
#Region " PO Item Details "
        Public Sub DisplayPOItemDetails()
            Dim strItemRef, strValue, strValue2, strAnchor As String
            Dim strToolTip, strItemBody As String
            Dim iStatus As Integer
            Dim IsInspectionHistory As Boolean
            If dtItemHdr.Rows.Count < 1 Then Exit Sub

            IsInspectionHistory = FrontObject.ComputeDataTable(dtItemHdr, "SUM(EarlierInspected)", "1=1") > 0

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemList")
            ' ========= PO Item Details ======================================================================
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' ---- Title --------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver questext2 Bold SmallCaps'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTree(" & Chr(34) & "ItemList" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgItemList' id='exImgItemList' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='7' width='97%' align='left' valign='middle' class='BorderRightWhite BorderTopSilver questext2 Bold SmallCaps'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_Digitals' name='anctblQRItemDetails_Digitals' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "ItemList" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>Item Details</a>")
            Response.Write("</td>")

            Response.Write("<td nowrap align='right' width='1%' class='BorderTopSilver' valign='middle' id='exItemList' name='exItemList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<a href='javascript:OpenPOItemHelp()' class='AncHomePage XXSmall'>Add</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='center' valign='middle' class='BorderTopSilver BorderRightSilver'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            ' ================= Item List ===========================================================
            Response.Write("<tr id = 'exItemList' name = 'exItemList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' valign='top' class='silver BorderLeftSilver BorderRightSilver BorderTopWhite'>")

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            ' ---- Column Heading -----------------------------------------
            ' Row 1
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap colspan='5' rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Item Reference</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>TnA<br />Target<br />Date</td>")
            Response.Write("<td nowrap colspan='" & (3 + IIf(IsInspectionHistory, 1, 0)) & "' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Quantity</td>")
            Response.Write("<td nowrap colspan='6' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Inspection<br/>Status</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XXSmall'>Remove")
            '' If intMode > 0 And dtItemHdr.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' value='1' onclick='javascript:checkAll(GetValueObj('chkRemovePOItem'), this.checked, true)' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' Row 2
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Order</td>")
            If IsInspectionHistory Then Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Inspected<br />-Till-Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Offered</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Accepted</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Packaging-<br />Appearance<br/>And Labeling</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Packaging-<br />Measurement,<br/> Weight and<br/>Quantity</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Barcode</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>On-Site<br/>Tests</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Workman-Ship</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Overall<br />Inspection<br />Result</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------


            ' ==== Details Band =================================================================================
            strValue = "" : strToolTip = ""
            For intLoop = 0 To dtItemHdr.Rows.Count - 1
                ''drItem = dtQRItemHdr0.Select("ItemID = '" & Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) & "' AND ISNULL(ColorID,'') = '" & Trim(dtItemHdr.Rows(intLoop).Item("ColorID")) & "' ")
                strItemRef = Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef"))
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strValue2 = Trim(dtItemHdr.Rows(intLoop).Item("ItemNo"))
                Else
                    strValue2 = FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)
                End If

                If Trim(strItemRef) = "" Then
                    strItemRef = strValue2
                    ' Else : strItemRef &= strValue2
                End If
                If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemRef &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))

                strAnchor = "javascript:ShowQRItemDetails(" & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("ItemID")) & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("ColorID")) & Chr(34) & ")"
                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)), "'", "&#039;")
                If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemBody &= " (" & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")), "'", "&#039;") & ")"
                strItemBody &= "<br /><br />"
                strToolTip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strToolTip = "title='header=[" & Replace(dtItemHdr.Rows(intLoop).Item("ItemNo"), "'", "&#039;") & "&nbsp;-&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                Response.Write("<tr class='white'>")
                Response.Write("<td " & strToolTip & " nowrap width='1%' align='right' valign='middle' class='BorderTop questext'>" & (intLoop + 1) & ".</td>")

                ' Item Status
                iStatus = Val(dtItemHdr.Rows(intLoop).Item("ItemStatus"))
                strValue = FrontObject.PurchaseOrderStatus(iStatus, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                strValue2 = FrontObject.PurchaseOrderStatus(iStatus, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                Response.Write("<td " & strToolTip & " nowrap width='1%' align='right' valign='middle' class='BorderTop yellow questext'>")
                If Trim(strValue) <> "" Then
                    Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td " & strToolTip & " nowrap width='1%' align='right' valign='middle' class='BorderTop yellow'>")
                Response.Write("<img name='hdErrorFlag' id='hdErrorFlag' style='visibility:hidden' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/flag_red.gif' />")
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
                Response.Write("</td>")

                ' Item Reference
                Response.Write("<td " & strToolTip & " nowrap align='left' valign='middle' class='BorderRight BorderTop yellow questions'>")
                Response.Write("<a href='" & strAnchor & "' class='AncHomePage'>" & Trim(strItemRef) & "</a>&nbsp;</td>")

                ' Item Description
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr"))
                If Trim(strValue) = "" Then strValue = Trim(dtItemHdr.Rows(intLoop).Item("ItemDescr"))
                Response.Write("<td " & strToolTip & " align='left' valign='middle' class='BorderRight BorderTop yellow questext2'>")
                Response.Write("<a href='" & strAnchor & "' class='AncHomePage'>" & strValue & "</a>&nbsp;</td>")

                ' TnA Target Date
                Response.Write("<td " & strToolTip & " nowrap align='left' valign='middle' class='BorderRight BorderTop yellow questext2'>")
                If Trim(dtItemHdr.Rows(intLoop).Item("POItemDtlRowID")) <> "" And Not IsDBNull((dtItemHdr.Rows(intLoop).Item("EstimatedDt"))) Then
                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "PTNA" & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("POItemDtlRowID")) & Chr(34) & ", " & Chr(34) & "301016000" & Chr(34) & ")' class='questions'>")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EstimatedDt")) & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Order Qty
                Response.Write("<td " & strToolTip & " align='right' valign='middle' class='BorderRight BorderTop yellow questext2'>&nbsp;")
                If Trim(dtItemHdr.Rows(intLoop).Item("POItemHdrID")) <> "" And Val(dtItemHdr.Rows(intLoop).Item("OrderQty")) > 0 Then
                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("POID")) & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("POItemHdrID")) & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='questions'>")
                    Response.Write(Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "</a>")
                End If
                Response.Write("</td>")

                ' Inspected-T-D
                If IsInspectionHistory Then
                    Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop yellow questext2'>&nbsp;")
                    If Trim(dtItemHdr.Rows(intLoop).Item("POItemDtlRowID")) <> "" And Val(dtItemHdr.Rows(intLoop).Item("EarlierInspected")) > 0 Then
                        Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "QRN" & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(intLoop).Item("POItemDtlRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ")' class='questions'>")
                        Response.Write(Format(dtItemHdr.Rows(intLoop).Item("EarlierInspected"), "##,##0.####") & "</a>")
                    End If
                    Response.Write("</td>")
                End If

                ' Offered Qty
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop yellow questext2'>&nbsp;")
                If Val(dtItemHdr.Rows(intLoop).Item("AvailableQty")) > 0 Then
                    Response.Write("<a href='" & strAnchor & "' class='AncHomePage'>")
                    Response.Write(Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "##,##0.####") & "</a>")
                End If
                Response.Write("<input type='hidden' id='txtAvailableQty' name='txtAvailableQty' value='" & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "0.####") & "' />")
                Response.Write("</td>")

                ' Accepted Qty
                strValue = ""
                If Val(dtItemHdr.Rows(intLoop).Item("AcceptedQty")) > Val(dtItemHdr.Rows(intLoop).Item("OrderQty")) - Val(dtItemHdr.Rows(intLoop).Item("EarlierInspected")) Then strValue = "style='color:red'"
                Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop yellow questext2'>&nbsp;")
                '   If Val(dtItemHdr.Rows(intLoop).Item("AcceptedQty")) > 0 Then
                Response.Write("<a href='" & strAnchor & "' class='AncHomePage' " & strValue & ">")
                Response.Write(Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "##,##0.####") & "</a>")
                'End If
                Response.Write("<input type='hidden' id='txtAcceptedQty' name='txtAcceptedQty' value='" & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "0.####") & "' />")
                Response.Write("</td>")

                ' PKG Appearance And Labeling
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("PKG_App_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext'>")
                Response.Write("<a href='" & strAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' PKG Measurement
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("PKG_Me_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext'>")
                Response.Write("<a href='" & strAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' Barcode
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("Barcode_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext'>")
                Response.Write("<a href='" & strAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' On-Site Test_
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("OnSiteTest_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext'>")
                Response.Write("<a href='" & strAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' WorkmanShip
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("WorkmanShip_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext'>")
                Response.Write("<a href='" & strAnchor & "' class='questions'>" & strValue & "</a>&nbsp;</td>")

                ' Overall
                strValue = Trim(dtItemHdr.Rows(intLoop).Item("Overall_InspectionResult"))
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop yellow questext bold'>")
                Response.Write("<a href='" & strAnchor & "' class='AncHomePage'>" & strValue & "</a>&nbsp;</td>")

                ' Remove Columns
                Response.Write("<td align='center' valign='middle' class='BorderTop'>&nbsp;")
                If intMode > 0 Then Response.Write("<input type=checkbox id='chkRemovePOItem' name='chkRemovePOItem' " & IIf(dtItemHdr.Rows(intLoop).Item("RemoveFlag") > 0, " checked ", "") & " value='" & dtItemHdr.Rows(intLoop).Item("pRowID") & "|" & Replace(strItemRef, "'", "&#39;") & "' />")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")

            Next
            ' ===================================================================================================

            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '=======================================================================================

            '' ------------- Legends ---------------------------------------
            Response.Write("<tr id='exItemList' name='exItemList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTop BorderLeftSilver BorderRightSilver questext2'>")

            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
            If IsPOApprovalEnabled Then
                Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                    & " &nbsp;" & FrontObject.PurchaseOrderStatus(70, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
            End If
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & ";&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            '' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td  colspan='8' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("<td width='1%' class='BorderTopSilver' id='exItemList' name='exItemList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>&nbsp;</td>")
            Response.Write("<td  colspan='1' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Inspection Report Comments "
        Public Sub DisplayInspectionReportComments()
            If Trim(dtHdr.Rows(0).Item("pRowId")) = "" Then Exit Sub
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Comments")
            ' ========= Inspection Report Comments ===========================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver BorderBottomWhite questions Bold'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                              " onclick='ShowTree(" & Chr(34) & "Comments" & Chr(34) & ")' " & _
                              " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                      & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                              " name='exImgComments' id='exImgComments' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  width = '97%' colspan='3' align='left' valign='middle' class='BorderRightWhite BorderTopSilver BorderBottomWhite questions Bold'>")
            Response.Write("&nbsp;<a id='ancComments' name='ancComments' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "Comments" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>Comments</a>")
            Response.Write("</td>")

            Response.Write("<td nowrap width = '1%' align='right' valign='middle' class='BorderRightWhite BorderTopSilver BorderBottomWhite' id='exComments' name='exComments' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<a href='javascript:AddComments(2)' class='AncHomePage XXSmall'>Add</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td nowrap  width = '1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderBottomWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exComments' name='exComments' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver' colspan='6'>")
            Response.Write("<table class='MultiListComments' id='tblComments' name='tblComments' cellspacing='0' cellpadding='1' width='100%' border='1' borderColor='silver' onLoad=LoadComments()>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td  colspan='6' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
            ' ========= End - Inspection Report Comments =====================================================

        End Sub
#End Region
        'Private Sub BuildDocMenu()
        '    mnuDocPrint.Visible = Trim(strpRowID) <> ""
        '    If Not mnuDocPrint.Visible Then Exit Sub

        '    Dim strSql, strWhere As String

        '    ' --- Build Where Clause ------------------------
        '    strWhere = ""
        '    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) > 0 Then strWhere = " And opt.OpenMode > 1 "
        '    ' -----------------------------------------------

        '    ' --- Load Doc List -----------------------------
        '    strSql = "Select 1 As id, Convert(int, null) As Parent_ID, " & _
        '        " Convert(varchar(255), '<span class=XXSmall>Print</span>') As Title, Convert(varchar(255), '') As URL, Convert(varchar(255), '') As Image, 0 As Sequence " & _
        '        " Where 1=1 " & _
        '        "           UNION               " & _
        '        " Select Convert(int, Substring(opt.OptionID,7,3)) As id, 1 As Parent_ID, " & _
        '        " Title = (Case lTrim(rTrim(opt.MoreDetails)) When '' Then lTrim(rTrim(opt.OptionName)) Else lTrim(rTrim(opt.MoreDetails)) End), " & _
        '        " 'javascript:PrintDOC('''+opt.Param+''','+Str(opt.OpenMode,1)+',''INSP'')' As URL, " & _
        '        " Convert(varchar(255), '') As Image, Convert(int, Substring(opt.OptionID,7,3)) As Sequence " & _
        '        " From OptionTable opt " & _
        '        " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' And ur.OptionID = opt.OptionID " & _
        '        " Where opt.ParentID Like '900084000' And opt.Applicability = 'F' " & strWhere & " " & _
        '        " Order by ID "
        '    DataSet = CommonFxn.GetData(strSql)
        '    ' -----------------------------------------------

        '    ' --- Reload If Single Option -------------------
        '    If DataSet.Tables(0).Rows.Count = 2 Then
        '        strSql = "Select Convert(int, Substring(opt.OptionID,7,3)) As id, Convert(int, null) As Parent_ID, " & _
        '            " Title = '<span class=XXSmall>' + (Case lTrim(rTrim(opt.MoreDetails)) When '' Then lTrim(rTrim(opt.OptionName)) Else lTrim(rTrim(opt.MoreDetails)) End) + '</span>', " & _
        '            " 'javascript:PrintDOC('''+opt.Param+''','+Str(opt.OpenMode,1)+',''INSP'')' As URL, " & _
        '            " Convert(varchar(255), '') As Image, 0 As Sequence " & _
        '            " From OptionTable opt " & _
        '            " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' And ur.OptionID = opt.OptionID " & _
        '            " Where opt.ParentID Like '900084000' And opt.Applicability = 'F' " & strWhere & " " & _
        '            " Order by ID "
        '        DataSet = CommonFxn.GetData(strSql)
        '    End If
        '    ' -----------------------------------------------

        '    ' --- Clear Menu --------------------------------
        '    FrontObject.ClearSolpartMenu(mnuDocPrint)
        '    ' -----------------------------------------------

        '    ' --- Fill Menu with Document List ---------------
        '    mnuDocPrint.BindDataTable(DataSet.Tables(0), "")
        '    ' -----------------------------------------------
        '    mnuDocPrint.Visible = DataSet.Tables(0).Rows.Count > 0
        'End Sub

#End Region

#Region " Save Data "
        Private Sub btnSave_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSave.ServerClick
            Dim blnHdrDirty, blnCommentsDirty As Boolean

            ' -- Get Form Values into Datatable -----------------------------------
            blnHdrDirty = GetQRHeader()
            blnCommentsDirty = GetQRComments()
            ' ---------------------------------------------------------------------

            ' -- Save Datatables to Database --------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            '-- Remove Items -----------------------------------------
            If Not RemoveQRPOItem() Then
                ErrorCode2Msg("Could not remove some of the items!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            If blnHdrDirty Then
                If strpRowID <> "" Then
                    strQry = " Update QRFeedbackHdr Set " & _
                        " InspectionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"))) & ", " & _
                        " VendorAddress = " & IIf(Trim(dtHdr.Rows(0).Item("VendorAddressID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorAddressID") & "'") & ", " & _
                        " VendorContact = '" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "''") & "', " & _
                        " InspectorID = " & IIf(Trim(dtHdr.Rows(0).Item("InspectorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("InspectorID") & "'") & ", " & _
                        " InspectionLevel = " & IIf(Trim(dtHdr.Rows(0).Item("InspectionLevelID")) = "", "Null", "'" & dtHdr.Rows(0).Item("InspectionLevelID") & "'") & ", " & _
                        " QLMajor = " & IIf(Trim(dtHdr.Rows(0).Item("QLMajorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QLMajorID") & "'") & ", " & _
                        " QLMinor = " & IIf(Trim(dtHdr.Rows(0).Item("QLMinorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QLMinorID") & "'") & ", " & _
                        " AQLFormula = " & dtHdr.Rows(0).Item("AQLFormula") & ", " & _
                        " AutoFillQty = " & dtHdr.Rows(0).Item("AutoFillQty") & ", " & _
                        " AutoFillAcceptedQty = " & dtHdr.Rows(0).Item("AutoFillAcceptedQty") & ", " & _
                        " AutoFillCarton = " & dtHdr.Rows(0).Item("AutoFillCarton") & ", " & _
                        " Status = '" & dtHdr.Rows(0).Item("Status") & "', " & _
                        " SampleCodeID = " & IIf(Trim(dtHdr.Rows(0).Item("SampleCodeID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("SampleCodeID") & "'")) & ", " & _
                        " AvailableQty = " & dtHdr.Rows(0).Item("AvailableQty") & ", AllowedInspectionQty = " & dtHdr.Rows(0).Item("AllowedInspectionQty") & ", " & _
                        " InspectedQty = " & dtHdr.Rows(0).Item("InspectedQty") & ", AcceptedQty = " & dtHdr.Rows(0).Item("AcceptedQty") & ", " & _
                        " CartonsPacked = " & dtHdr.Rows(0).Item("CartonsPacked") & ", AllowedCartonInspection = " & dtHdr.Rows(0).Item("AllowedCartonInspection") & ", " & _
                        " CartonsInspected = " & dtHdr.Rows(0).Item("CartonsInspected") & ", " & _
                        " CritialDefectsAllowed = " & dtHdr.Rows(0).Item("CritialDefectsAllowed") & ", " & _
                        " MajorDefectsAllowed = " & dtHdr.Rows(0).Item("MajorDefectsAllowed") & ", " & _
                        " MinorDefectsAllowed = " & dtHdr.Rows(0).Item("MinorDefectsAllowed") & ", " & _
                        " TypeofInspection = '" & dtHdr.Rows(0).Item("TypeofInspection") & "', " & _
                        " InspectionPlan =  '" & dtHdr.Rows(0).Item("InspectionPlan") & "', " & _
                        " SamplingPlan =  '" & dtHdr.Rows(0).Item("SamplingPlan") & "', " & _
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
                Else : Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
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

            If blnCommentsDirty Then
                If Not SaveQRComments() Then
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
                            " EstimatedDt=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"))) & ", " & _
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
        Private Function UpdatePOTnA(ByVal strNewStatus As String, ByVal IsStatusChanged As Boolean) As Boolean
            Dim intLoop As Integer
            Dim strQry As String

            For intLoop = 0 To dtItemHdr.Rows.Count - 1
                ' ---- If Accepted Full - Update POTnA->Activity->ActualDt with InspectionDT ------------------------------------
                If dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") = 0 And InStr("--40--45--50--", Trim(strNewStatus)) > 0 And dtItemHdr.Rows(intLoop).Item("RemoveFlag") < 1 Then
                    strQry = " Update POTnA Set  " & _
                        " ActualDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"))) & ", " & _
                        " recDt = getdate(), recUser='" & CommonFxn.User.ID & "' " & _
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
                        & " on " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")) _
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
                    'If dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("CriticalDefect") > 0 Then
                    '    strQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefect"), "##,##0") & " pieces have Critical Defects."
                    'ElseIf dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("MajorDefect") > 0 Then
                    '    strQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("MajorDefect"), "##,##0") & " pieces have Major Defects."
                    'ElseIf dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("MinorDefect") > 0 Then
                    '    strQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("MinorDefect"), "##,##0") & " pieces have Minor Defects."
                    'End If

                ElseIf InStr("--60--62--", Trim(strNewStatus)) > 0 Then ' Rejected / Resubmit
                    strQry = "Lot Rejected." & Chr(34) & Chr(13) _
                        & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " done on " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & " is Rejected."

                ElseIf Trim(strNewStatus) = "20" Then           ' Plan Aborted
                    strQry = "Inspection Aborted." & Chr(34) & Chr(13) _
                        & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")) _
                        & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                        & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                        & " has been Aborted."

                ElseIf Trim(strNewStatus) = "10" Then           ' Plan Ready
                    strQry = "Inspection Planned." & Chr(34) & Chr(13) _
                        & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                        & " is planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")) _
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

        Private Function RemoveQRPOItem() As Boolean
            Dim i As Integer
            Dim strTemp, arrCheck(), arrChk() As String
            Dim blnDeleted As Boolean
            strTemp = Trim(Request("chkRemovePOItem"))
            If Trim(strTemp) = "" Then Return True

            arrCheck = Split(strTemp, ",")
            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                blnDeleted = POFxn.RemoveQualityReportItem(strpRowID, arrChk(0), 1)
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(blnDeleted, 1, 0) & "`" & Trim(arrChk(1))
            Next
            Return True
        End Function
#Region " Get Header Data "
        Private Function GetQRHeader() As Boolean
            Dim blnDirty, blnPOStatusDirty As Boolean
            Dim TempArr(2) As String

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerID", Request("hdCustomerID"), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Request("hdVendorID"), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorAddressID", cboVendorAddress.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorContact", Trim(Request("txtVenContact")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectorID", cboInspectorId.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Inspector", cboInspectorId.SelectedItem.Text, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectionDt", Request("txtInspectionDate"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectionLevelID", cboInspectionLvl.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QLMajorID", cboQLMajor.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QLMinorID", cboQLMinor.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Status", cboStatus.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TypeofInspection", cboTypeInspection.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectionPlan", cboInspetionPlan.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SamplingPlan", cboSamplePlan.SelectedValue, blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AQLFormula", Val(Request("hdAQLFormula")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AutoFillQty", Val(Request("chkAutoFillQty")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AutoFillAcceptedQty", Val(Request("chkAutoFillAcceptedQty")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AutoFillCarton", Val(Request("chkAutoFillCarton")), blnDirty)

            blnPOStatusDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POQAStatusID", cboPOQAStatus.SelectedValue, blnPOStatusDirty)

            If blnPOStatusDirty And Trim(Request("hdChangeReason")) <> "" Then
                TempArr = Split(Trim(Request("hdChangeReason")), "|")
                If TempArr.Length < 2 Then ReDim Preserve TempArr(1)
                dtHdr.Rows(0).Item("POQAStatusChangeID") = TempArr(0)
                dtHdr.Rows(0).Item("POQAStatusChangeDs") = TempArr(1)
                dtHdr.Rows(0).Item("POQAStatusChangeDescr") = TempArr(1)
                dtHdr.Rows(0).Item("POStatusDirty") = 1 : blnDirty = True
            End If

            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SampleCodeID", Trim(Request("hdSampleCodeID")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SampleSizeDescr", Trim(Request("txtSampleSizeCodeDescr")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AvailableQty", Val(Request("txtTotalAvailableQty")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AllowedInspectionQty", Val(Request("txtSampleSizeCodeQty")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InspectedQty", Val(Request("txtTotalInspectedQty")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AcceptedQty", Val(Request("txtTotalAcceptedQty")), blnDirty)

            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CartonsPacked", Val(Request("txtTotalCartonsPacked")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AllowedCartonInspection", Val(Request("txtTotalToInspectCartons")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CartonsInspected", Val(Request("txtTotalInspectedCartons")), blnDirty)

            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CriticalDefect", Val(Request("txtTotalCritical")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MajorDefect", Val(Request("txtTotalMajor")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MinorDefect", Val(Request("txtTotalMinor")), blnDirty)

            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CritialDefectsAllowed", Val(Request("txtCriticalDefectsAllowed")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MajorDefectsAllowed", Val(Request("txtMajorDefectsAllowed")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MinorDefectsAllowed", Val(Request("txtMinorDefectsAllowed")), blnDirty)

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
        'Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
        '    If strDataType = "D" Then
        '        Dim strObjVal As String
        '        strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue)
        '        If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
        '            dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
        '            Return True
        '        ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
        '            dtHdr.Rows(0).Item(strFieldName) = strObjVal
        '            Return True
        '        ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
        '            If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
        '                dtHdr.Rows(0).Item(strFieldName) = strObjVal
        '                Return True
        '            End If
        '        End If
        '    Else
        '        If Trim(dtHdr.Rows(0).Item(strFieldName)) <> strObjectValue Then
        '            dtHdr.Rows(0).Item(strFieldName) = strObjectValue
        '            Return True
        '        End If
        '    End If
        '    Return blnDirty
        'End Function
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

            If Trim(Request("hdSave")) = "" Then Return True

            arrType = Split(Request("hdSave"), "|~!")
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
            blnRefresh = True
        End Sub
#End Region

#Region " Rework Section "
        Protected Sub btnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            UpdatePOTnA(IIf(Val(dtHdr.Rows(0).Item("Status")) > 30, "30", "00"), True)
            strQry = " Update QRFeedbackHdr set " & _
               " Status = '" & IIf(Val(dtHdr.Rows(0).Item("Status")) > 30, "30", "00") & "', " & _
               " recApproveDt=null, recApproveUser=null, recDirty=1, recEnable=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
               " Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "QRFeedbackHdr") < 0 Then
                ErrorCode2Msg("Could not Update Header Information !!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            CommonFxn.ExecuteQuery("Commit Tran")

            LoadDataTables()
            ErrorCode2Msg("")
            blnRefresh = True
            'cboStatus.SelectedValue = dtHdr.Rows(0).Item("Status")

            FrontObject.FindDropDown(cboStatus, dtHdr.Rows(0).Item("Status"))

        End Sub
#End Region

#Region " QA Approval "
        Protected Sub btnQAApproval_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnQAApproval.ServerClick
            If Not POFxn.SetQRApproveStatus(Trim(strpRowID), UCase(sender.Value) = "APPROVE") Then Exit Sub
            LoadDataTables()
            ErrorCode2Msg("")
            blnRefresh = True
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            Dim strValue As String

            ' ----- Register for AJAX v1 -------------------------------
            sbScript.Append(" <script type='text/jscript' language='javascript' src='ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append(" <script type='text/jscript' language='javascript' src='ajax/BuyerEaseBH.InspectionEntryX,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ---------------------------------------------------------

            ' ----- Register HTC Classes --------------------------------------
            sbScript.Append(" <style type='text/css'>.MultiListComments { BEHAVIOR: url(HTC/QRInspectionComments.htc) }	</style>" & vbNewLine)
            ' -----------------------------------------------------------------


            sbScript.Append("           " & vbNewLine)
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("           " & vbNewLine)

            '------------------- Load Comment -----------------------------------------------------
            sbScript.Append(" function LoadComments()" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)

            Dim intLoop1 As Integer
            Dim strValueID, strValueDescr As String
            sbScript.Append("tblComments.heading = 'Sr. No.|Comments|Remove';")
            For intLoop1 = 0 To dtQRComment.Rows.Count - 1
                strValueID = IIf(Trim(dtQRComment.Rows(intLoop1).Item("pRowID")) = "", "New " & intLoop1, Trim(dtQRComment.Rows(intLoop1).Item("pRowID")))
                strValueDescr = Replace(Replace(Replace(Trim(dtQRComment.Rows(intLoop1).Item("Comments")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                   & "|" & Val(dtQRComment.Rows(intLoop1).Item("RemoveFlag"))
                sbScript.Append("tblComments.addItem('" & strValueDescr & "', '" & strValueID & "', " & intMode & ");" & vbNewLine)
            Next
            sbScript.Append("   if(tblComments.records < 1) AddComments(0);" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            '--------------------------------------------------------------------------------------

            '------------------- Add Comment ------------------------------------------------------
            sbScript.Append(" function AddComments(jCalledFrom) {   " & vbNewLine)
            sbScript.Append("   var ObjDescr = GetValueObj('txtDescr');" & vbNewLine)
            sbScript.Append("   tblComments.addItem('||','New '+tblComments.records," & intMode & " );" & vbNewLine)
            sbScript.Append("   if(jCalledFrom > 0 && ObjDescr != null)" & vbNewLine)
            sbScript.Append("   {" & vbNewLine)
            sbScript.Append("    if(ObjDescr.length != null) ObjDescr[ObjDescr.length-1].focus();" & vbNewLine)
            sbScript.Append("    else ObjDescr.focus();" & vbNewLine)
            sbScript.Append("    }" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '--------------------------------------------------------------------------------------
            ' ========= End - Inspection Report's Comments related functionality ======================================

            ' ========= Save Funcitons ================================================================================
            '------------------- Check Deviations -------------------------------------------------
            sbScript.Append(" function CheckDeviation() { " & vbNewLine)
            sbScript.Append("   var oPOStatus, oFlag, iPOStatus=0;" & vbNewLine)
            sbScript.Append("   oPOStatus = GetValueObj('hdPOStatus');" & vbNewLine)
            sbScript.Append("   oFlag = GetValueObj('hdErrorFlag');" & vbNewLine)
            sbScript.Append("   if(oPOStatus == null) return true;" & vbNewLine)

            sbScript.Append("   if(oPOStatus.length == null) {" & vbNewLine)
            sbScript.Append("                   if(getNumeric(oPOStatus.value) > 0) { " & vbNewLine)
            sbScript.Append("                       iPOStatus = getNumeric(oPOStatus.value);" & vbNewLine)
            sbScript.Append("                       if(oFlag != null) oFlag.style.visibility='';" & vbNewLine)
            sbScript.Append("                   } // " & vbNewLine)
            sbScript.Append("                   else if(oFlag != null) oFlag.style.visibility='hidden';" & vbNewLine)
            sbScript.Append("           } " & vbNewLine)
            sbScript.Append("       else { " & vbNewLine)
            sbScript.Append("               for(i=0; i < oPOStatus.length;i++) { " & vbNewLine)
            sbScript.Append("                       if(getNumeric(oPOStatus[i].value) > 0) { " & vbNewLine)
            sbScript.Append("                       iPOStatus = getNumeric(oPOStatus[i].value);" & vbNewLine)
            sbScript.Append("                       if(oFlag != null && oFlag[i] != null) oFlag[i].style.visibility='';" & vbNewLine)
            sbScript.Append("                   } // " & vbNewLine)
            sbScript.Append("                    else if(oFlag != null && oFlag[i] != null) oFlag[i].style.visibility='hidden';" & vbNewLine)
            sbScript.Append("               } // for " & vbNewLine)
            sbScript.Append("           }	" & vbNewLine)

            sbScript.Append("       if(iPOStatus > 0) {" & vbNewLine)
            sbScript.Append("           alert('Inspection has items / POs that are '+( (intPOStatus==65) ? 'Closed' : ( (intPOStatus==50) ? 'Cancelled' : 'On Hold' ) ) + '.\n\nYou are requested to contact the respective merchandiser(s) before accepting the report.');" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       } // " & vbNewLine)

            sbScript.Append("       return true;" & vbNewLine)
            sbScript.Append(" }	" & vbNewLine)
            '--------------------------------------------------------------------------------------

            '------------------- Check PO TnA End Date --------------------------------------------
            ' 0~Target Date upto TnA End Date|1~Target Date upto Latest Delivery Date|2~Target Date upto PO ETD Date|3~Target Date irrespective of Latest Delivery Or PO ETD Date
            If iRule_POTnATargetDate < 1 Then
                strValue = "TnA End"
            ElseIf iRule_POTnATargetDate < 2 Then
                strValue = "Latest Delivery"
            ElseIf iRule_POTnATargetDate < 3 Then
                strValue = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~25"))
            Else : strValue = ""
            End If

            sbScript.Append("function CheckPOTnAEndDate() { " & vbNewLine)
            If Trim(strValue) = "" Then sbScript.Append("  return true;" & vbNewLine)
            sbScript.Append("   var oTnAEndDt, oInspDt, oFlag, iError=0;" & vbNewLine)
            sbScript.Append("   oTnAEndDt = GetValueObj('hdTnAEndDt');" & vbNewLine)
            sbScript.Append("   oInspDt = GetValueObj('txtInspectionDate');" & vbNewLine)
            sbScript.Append("   oFlag = GetValueObj('hdErrorFlag');" & vbNewLine)
            sbScript.Append("   if(oTnAEndDt == null || oInspDt == null) return true;" & vbNewLine)

            sbScript.Append("   if(oTnAEndDt.length == null) {" & vbNewLine)
            sbScript.Append("                   if(!IsBlank(oTnAEndDt.value) && compareDateV5( oInspDt.value, oTnAEndDt.value, 0) > 0) { " & vbNewLine)
            sbScript.Append("                       iError += 1;" & vbNewLine)
            sbScript.Append("                       if(oFlag != null) oFlag.style.visibility='';" & vbNewLine)
            sbScript.Append("                   } // " & vbNewLine)
            sbScript.Append("                   else if(oFlag != null) oFlag.style.visibility='hidden';" & vbNewLine)
            sbScript.Append("           } " & vbNewLine)
            sbScript.Append("       else { " & vbNewLine)
            sbScript.Append("               for(i=0; i < oTnAEndDt.length;i++) { " & vbNewLine)
            sbScript.Append("                   if(!IsBlank(oTnAEndDt[i].value) && compareDateV5( oInspDt.value, oTnAEndDt[i].value, 0) > 0) { " & vbNewLine)
            sbScript.Append("                       iError += 1;" & vbNewLine)
            sbScript.Append("                       if(oFlag != null && oFlag[i] != null) oFlag[i].style.visibility='';" & vbNewLine)
            sbScript.Append("                   } // " & vbNewLine)
            sbScript.Append("                   else if(oFlag != null && oFlag[i] != null) oFlag[i].style.visibility='hidden';" & vbNewLine)
            sbScript.Append("               } // for " & vbNewLine)
            sbScript.Append("           }	" & vbNewLine)

            sbScript.Append("       if(iError > 0) {" & vbNewLine)
            sbScript.Append("           alert('Inspection date cannot be beyond " & strValue & "');" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       } // " & vbNewLine)

            sbScript.Append("       return true;" & vbNewLine)
            sbScript.Append(" }	" & vbNewLine)
            '--------------------------------------------------------------------------------------

            '------------------- Submit Button-----------------------------------------------------
            sbScript.Append(" function callSubmit() { " & vbNewLine)
            sbScript.Append("      var ObjStatus = GetValueObj('" & cboStatus.ClientID & "');" & vbNewLine)
            sbScript.Append("      var ObjRefresh = GetValueObj('hdRefresh');" & vbNewLine)
            sbScript.Append("      var ObjDescr = GetValueObj('txtDescr');" & vbNewLine)
            sbScript.Append("      var ObjAcceptedQty = GetValueObj('txtAcceptedQty');" & vbNewLine)

            sbScript.Append("       if(ObjStatus != null) //Checking for any deviation from the prescribed value " & vbNewLine)
            sbScript.Append(" 	    {" & vbNewLine)
            sbScript.Append(" 	        var strPlanStatus='00', AlertReqdForStatus = '--40--45--50--', TnAEndDateForStatus = '--10--30--';" & vbNewLine)
            sbScript.Append("           strPlanStatus = ObjStatus.value;" & vbNewLine)

            sbScript.Append("           if(ObjRefresh.value != '1' && AlertReqdForStatus.indexOf(strPlanStatus) >= 0 )" & vbNewLine)
            sbScript.Append("           {" & vbNewLine)
            sbScript.Append(" 	            if(!CheckDeviation()) return;" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)

            sbScript.Append("           if(ObjRefresh.value != '1' && strPlanStatus == '00')" & vbNewLine)
            sbScript.Append("           {" & vbNewLine)
            sbScript.Append(" 	            if(confirm('Do you want to make the status as " & Chr(34) & "PLAN READY" & Chr(34) & "') )" & vbNewLine)
            sbScript.Append("               {" & vbNewLine)
            sbScript.Append(" 	                ObjStatus.value = '10';" & vbNewLine)
            sbScript.Append("                   strPlanStatus = '10';" & vbNewLine)
            sbScript.Append("                }" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)

            sbScript.Append("           if(ObjRefresh.value != '1' && TnAEndDateForStatus.indexOf(strPlanStatus) >= 0 )" & vbNewLine)
            sbScript.Append("           {" & vbNewLine)
            sbScript.Append(" 	          if(!CheckPOTnAEndDate()) return;" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append(" 	    } // If ObjStatus " & vbNewLine)

            sbScript.Append(" 	    var ZeroAcceptedQty = false, NonZeroAcceptedQty = false;" & vbNewLine)
            sbScript.Append(" 	    if(ObjAcceptedQty != null) {" & vbNewLine)
            sbScript.Append("           if(ObjAcceptedQty.length == null) {" & vbNewLine)
            sbScript.Append("                      if(getNumeric(ObjAcceptedQty.value) <= 0) ZeroAcceptedQty = true;" & vbNewLine)
            sbScript.Append("                      if(getNumeric(ObjAcceptedQty.value) > 0) NonZeroAcceptedQty = true;" & vbNewLine)
            sbScript.Append("                   }" & vbNewLine)
            sbScript.Append("               else {" & vbNewLine)
            sbScript.Append(" 	                    for(i=0;i<ObjAcceptedQty.length && !ZeroAcceptedQty;i++) { " & vbNewLine)
            sbScript.Append("                           if(getNumeric(ObjAcceptedQty[i].value) <= 0) ZeroAcceptedQty = true;" & vbNewLine)
            sbScript.Append("                           if(getNumeric(ObjAcceptedQty[i].value) > 0) NonZeroAcceptedQty = true;" & vbNewLine)
            sbScript.Append("                       }" & vbNewLine)
            sbScript.Append("                   }" & vbNewLine)
            sbScript.Append(" 	    }" & vbNewLine)

            sbScript.Append(" 	    var NoComment = true, AcceptedStatus = '--40--45--50--'; RejectStatus = '--60--62--'; CommentsReqdForStatus = '', strStatus='00';" & vbNewLine)
            sbScript.Append("       CommentsReqdForStatus = '--20--45--50--60--62--65--' + ( ZeroAcceptedQty ? '40--' : '');" & vbNewLine)

            sbScript.Append(" 	    if(ObjDescr != null)" & vbNewLine)
            sbScript.Append(" 	    {" & vbNewLine)
            sbScript.Append("           if(ObjDescr.length == null) " & vbNewLine)
            sbScript.Append("                   NoComment = IsBlank(ObjDescr.value);" & vbNewLine)
            sbScript.Append("               else" & vbNewLine)
            sbScript.Append("                   {" & vbNewLine)
            sbScript.Append(" 	                    for(i=0;i<ObjDescr.length && NoComment;i++)" & vbNewLine)
            sbScript.Append("                           if(!IsBlank(ObjDescr[i].value)) NoComment = false;" & vbNewLine)
            sbScript.Append("                   }" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)

            sbScript.Append("       if(ObjStatus != null) {" & vbNewLine)
            sbScript.Append(" 	        strStatus = ObjStatus.value;" & vbNewLine)
            sbScript.Append("           if(AcceptedStatus.indexOf(strStatus) >= 0 && ZeroAcceptedQty)  {" & vbNewLine)
            sbScript.Append("               if( !confirm('SKUs are being accepted with ZERO Qty\n\nPlease confirm?') ) return;" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("           if(RejectStatus.indexOf(strStatus) >= 0 && NonZeroAcceptedQty)  {" & vbNewLine)
            sbScript.Append("               if( !confirm('SKUs have accepted quantites, whereas the report is rejected\n\nPlease confirm?') ) return;" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)

            sbScript.Append(" 	    if( CommentsReqdForStatus.indexOf(strStatus) >= 0 && NoComment)" & vbNewLine)
            sbScript.Append(" 	        {" & vbNewLine)
            sbScript.Append("               alert('Please specify the reason Why is Inspection ' + ObjStatus[ObjStatus.selectedIndex].text + ( ZeroAcceptedQty ? ' with ZERO as Accepted Qty' : '') + '?');" & vbNewLine)
            sbScript.Append("               if(ObjDescr == null) AddComments(2);" & vbNewLine)
            sbScript.Append("                   else if(ObjDescr.length == null)  ObjDescr.focus();" & vbNewLine)
            sbScript.Append("                       else ObjDescr[0].focus();" & vbNewLine)
            sbScript.Append("                   return;" & vbNewLine)
            sbScript.Append(" 	        }" & vbNewLine)
            sbScript.Append("       } // if(ObjStatus != null)" & vbNewLine)

            sbScript.Append("       if(!SaveComments()) return;" & vbNewLine)

            sbScript.Append("       if(!ChangePOQAStatus()) return;" & vbNewLine)

            sbScript.Append("       SetAttributeByID('" & btnSave.ClientID & "','','click','');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '--------------------------------------------------------------------------------------

            ' --------For Opening POQAStatus Change Dialog Box-------------------------------------
            sbScript.Append("function ChangePOQAStatus() { " & vbNewLine)
            sbScript.Append("   var oNew, sOld, arr;" & vbNewLine)
            sbScript.Append("   oNew = GetObjectByID('" & cboPOQAStatus.ClientID & "');" & vbNewLine)
            sbScript.Append("   sOld = GetValueByID('hdPOQAStatusID');" & vbNewLine)
            sbScript.Append(" 	if(oNew == null) return true;" & vbNewLine)
            sbScript.Append("   if (allTrim(oNew.value) == allTrim(sOld)) return true;" & vbNewLine)

            sbScript.Append("   arr = GetValueByID('hdChangeReason').split('|');" & vbNewLine)
            sbScript.Append("   jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=365&OptionID=" & strOptionID & "&CancelID='+arr[0]+'&CancelDs='+(arr.length > 1 ? arr[1] : 0)+'&ReturnField=hdChangeReason&PostActionButton=" & btnSave.ClientID & "', 'Specify Reason...', 1, false, false, 400, 300);" & vbNewLine)
            sbScript.Append("   return false;" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            '--------------------------------------------------------------------------------------

            '----------------- Save Comments ------------------------------------------------------
            sbScript.Append(" function SaveComments()	" & vbNewLine)
            sbScript.Append("    {" & vbNewLine)
            sbScript.Append("   	var i, strUserDetail='', strFldSep='!~|';" & vbNewLine)
            sbScript.Append("       var ObjDescr = GetValueObj('txtDescr');" & vbNewLine)
            sbScript.Append("   	if(ObjDescr == null) return true;" & vbNewLine)
            sbScript.Append("       if(ObjDescr.length == null) " & vbNewLine)
            sbScript.Append("           {" & vbNewLine)
            sbScript.Append("   		       strUserDetail = GetValue('hdpRowID')" & vbNewLine)
            sbScript.Append("   				+ strFldSep + ObjDescr.value" & vbNewLine)
            sbScript.Append("   				+ strFldSep + ((GetValueCheckbox('ChkUserRem')) ? 1 : 0); " & vbNewLine)
            sbScript.Append("            }" & vbNewLine)
            sbScript.Append("        else" & vbNewLine)
            sbScript.Append("            {" & vbNewLine)
            sbScript.Append("   			for(i=0;i<ObjDescr.length;i++)" & vbNewLine)
            sbScript.Append("   			    {" & vbNewLine)
            sbScript.Append("   					 strUserDetail += ((strUserDetail=='') ? '' : '|~!')" & vbNewLine)
            sbScript.Append("   						+ GetValue('hdpRowID', i)" & vbNewLine)
            sbScript.Append("   						+ strFldSep + ObjDescr[i].value" & vbNewLine)
            sbScript.Append("   						+ strFldSep + ((GetValueCheckbox('ChkUserRem', i)) ? 1 : 0); " & vbNewLine)
            sbScript.Append("   				  }" & vbNewLine)
            sbScript.Append("               }" & vbNewLine)
            sbScript.Append("   	GetValueObj('hdSave').value = strUserDetail;" & vbNewLine)
            sbScript.Append("   	return true; 	" & vbNewLine)
            sbScript.Append("  }    " & vbNewLine)
            '--------------------------------------------------------------------------------------
            '========= End - Save Funcitons ==========================================================================


            '========================= Open Inspection Printing Help===================================================
            '------------------- Open Inspection Report -------------------------------------------
            sbScript.Append(" function OpenInspectionreport(jModule,jRptType,jRowID)" & vbNewLine)
            sbScript.Append("       {" & vbNewLine)
            sbScript.Append("           if(jModule == 'Inspection') {" & vbNewLine)
            sbScript.Append("               window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportEntry.aspx?OptionID=" & strOptionID & " &pRowID='+jRowID+'&module=INSP&rptType='+jRptType+'');" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("           else if(jModule == 'Excel') {" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("           return;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            '--------------------------------------------------------------------------------------

            '------------------- Print ------------------------------------------------------------
            sbScript.Append(" function PrintDOC(jDocID, jMode, jModule)" & vbNewLine)
            sbScript.Append("   	{ " & vbNewLine)
            sbScript.Append("           switch (jMode)" & vbNewLine)
            sbScript.Append("           {" & vbNewLine)
            sbScript.Append("               case 1:" & vbNewLine)
            sbScript.Append("   		        window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportEntry.aspx?OptionID=" & strOptionID & " &pRowID=" & strpRowID & " &module='+jModule+'&rptType='+jDocID+'');" & vbNewLine)
            sbScript.Append("                   break;" & vbNewLine)
            sbScript.Append("               case 2:" & vbNewLine)
            sbScript.Append("   		        window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ExcelReport.aspx?OptionID=" & strOptionID & " &ParamInfo=" & strpRowID & " &module='+jModule+'&rptType='+jDocID+'');" & vbNewLine)
            sbScript.Append("                   break;" & vbNewLine)
            sbScript.Append("               default:" & vbNewLine)
            sbScript.Append("   		        window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportViewer.aspx?OptionID=" & strOptionID & " &ParamInfo=" & strpRowID & " &module='+jModule+'&rptType='+jDocID+'');" & vbNewLine)
            sbScript.Append("                   break;" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("   	}" & vbNewLine)
            '--------------------------------------------------------------------------------------

            '------------------- Open Po Item Help ------------------------------------------------
            sbScript.Append("   function OpenPOItemHelp() {	" & vbNewLine)
            sbScript.Append("       window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/QR/QRPOItemListHelp.aspx?OptionID=" & strOptionID & "&QRHdrID=' + GetValue(" & Chr(34) & "hdRowID" & Chr(34) & ") + ''); " & vbNewLine)
            sbScript.Append("  } " & vbNewLine)

            sbScript.Append("   function ShowQRItemDetails(jQRPOItemDtlID,jItemID,jColorID) {	" & vbNewLine)
            sbScript.Append("       window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/QR/QRPOItemDtlEntry.aspx?OptionID=" & strOptionID & "&QRHdrID='+ GetValue(" & Chr(34) & "hdRowID" & Chr(34) & ") + '&QRPOItemDtlID='+jQRPOItemDtlID+'&ItemId='+jItemID+'&ColorID='+jColorID+'');" & vbNewLine)
            sbScript.Append("  } " & vbNewLine)
            ' -------------------------------------------------------------------------------------

            '------------------- Open Po Item Help ------------------------------------------------
            sbScript.Append(" function jsContentPageLoad() { " & vbNewLine)
            sbScript.Append("     InitJS('INSPREPORTX', InspectionEntryX, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If

            If blnRefresh Then sbScript.Append("   SetParentAttributeByID('btnRefreshFromChild','','click','');" & vbNewLine)
            If (intCloseMe = 1) Then sbScript.Append("   CloseME(); " & vbNewLine)
            If (intOpenWindow = 1) Then sbScript.Append("  OpenPOItemHelp();  " & vbNewLine)
            If Not Page.IsPostBack Then sbScript.Append("  jsSetWindowPosition(980, screen.availHeight - 20, true);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            ' -------------------------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace


