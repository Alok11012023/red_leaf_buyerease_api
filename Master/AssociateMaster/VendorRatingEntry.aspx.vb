Imports System.IO
Namespace BuyerEaseBH

    Partial Class VendorRatingEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public ds As DataSet
        Public dtHdr, dtDtl, dtAct, dtTR As DataTable

        Public strOptionID, strGroupID, strPOTnARowID, strPOTypeID, strPOTypeDescr, strAuditLog, sVal, strQry As String
        Public intDtFormat, intMode As Int16
        Public blnTestReport, blnSelectItem, blnRefreshParent, blnAddItem, blnAddGroupTest, blnNotApplicable, IsPOApprovalEnabled As Boolean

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(VendorRatingEntry))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strGroupID = Trim(Request("pRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            blnAddItem = CommonFxn.GetOption("301019026")
            blnAddGroupTest = CommonFxn.GetOption("301019001")
            blnNotApplicable = CommonFxn.GetOption("301016063") 'TnA Activity Not Applicable

            Me.Title = "Group Testing"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' Load Header Info
            strQry = " Select hdr.CustomerID, cust.DisplayName As Customer, ISNULL(hdr.VendorID,'') As VendorID, ven.DisplayName As Vendor, hdr.Status, " & _
                " ActivityDoneCount =  (Select Count(*) From GroupTestingLog Where GroupID = '" & strGroupID & "' And ActualDt is not null And recEnable = 1), " & _
                " ReTestCount = (Select Count(*) From GroupTestingLog Where GroupID = '" & strGroupID & "' And Status in (30,40)), hdr.recAddDt " & _
                " From GroupTestingHdr hdr " & _
                " Inner Join AssoHeader cust on cust.pRowID = hdr.CustomerID " & _
                " Inner Join AssoHeader ven on ven.pRowID = hdr.VendorID " & _
                " Where hdr.pRowID = '" & strGroupID & "' "

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

            If dtHdr.Rows.Count < 1 Then Return False

            ' Load Saved PO Item Details
            strQry = "Select ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As PONO," & _
                " ISNULL(POHdr.IIPONO,'') As IIPONO, " & _
                " Case When ISNULL(POItemHdr.CustomerItemRef,'') = '' Then dbo.removeZero(ISNULL(Itm.ItemNo,''),3) " & _
                "       Else ISNULL(POItemHdr.CustomerItemRef,'') End " & _
                "		+ Case When ISNULL(genClr.MainDescr,'') <> '' Then '(' + ISNULL(genClr.MainDescr,'') + ')' Else '' End As CustomerItemRef, " & _
                " POHdr.pRowID As POID, POItemHdr.pRowID As POItemHdrID, POItemDtl.EndDt, POItemDtl.pRowID As POItemDtlID, POItemDtl.ItemID, " & _
                " TestValidUpto = ISNULL((Select Max(ValidUpto) From POTnATesting TR1 " & _
                "                           Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "                           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA1.ActivityID And ISNULL(gdActivity.numVal3,0) = 1 And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                "                           Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "                           Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "                           Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "                           Where PO1.CustomerID = POHdr.CustomerID " & _
                "                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                "                               And TR1.TestStatus <> 1 And Dtl1.ItemID = POItemDtl.ItemID) " & _
                "                       , Convert(datetime,null) ), " & _
                " POTnARowID = ISNULL((Select Top 1 pRowID From POTnA " & _
                "               Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And ISNULL(gdActivity.numVal3,0) in (1) And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                "               Where POTnA.POItemDtlRowID = POItemDtl.pRowID),'')," & _
                " dtl.pRowID As GTItemID, " & _
                " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt))) As DeliveryDt " & _
                " From GroupTestingItemHdr dtl " & _
                " Inner Join POItemDtl On POItemDtl.pRowID = dtl.POItemDtlID " & _
                " Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join ItemMst Itm On Itm.pRowID = POItemDtl.ItemID " & _
                " Left join GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " Where dtl.GroupID = '" & strGroupID & "' "


            ' Load remaining PO Received (not added in Group Testing)
            If Trim(strGroupID) <> "" AndAlso Val(dtHdr.Rows(0).Item("Status")) = 0 Then
                strQry &= " UNION SELECT DISTINCT ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As PONO, " & _
               " ISNULL(POHdr.IIPONo,'') As IIPONo, " & _
                 " Case When ISNULL(POItemHdr.CustomerItemRef,'') = '' Then dbo.removeZero(ISNULL(DtlItm.ItemNo,''),3) " & _
                "       Else ISNULL(POItemHdr.CustomerItemRef,'') End " & _
                "		+ Case When ISNULL(genClr.MainDescr,'') <> '' Then '(' + ISNULL(genClr.MainDescr,'') + ')' Else '' End As CustomerItemRef, " & _
                " POHdr.pRowID As POID, POItemHdr.pRowID As POItemHdrID, POItemDtl.EndDt, POItemDtl.pRowID As POItemDtlID, POItemDtl.ItemID, " & _
                " TestValidUpto = ISNULL((Select Max(ValidUpto) From POTnATesting TR1 " & _
                "                           Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "                           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA1.ActivityID And ISNULL(gdActivity.numVal3,0) = 1 And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                "                           Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "                           Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "                           Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "                           Where PO1.CustomerID = POHdr.CustomerID " & _
                "                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                "                               And TR1.TestStatus <> 1 And Dtl1.ItemID = POItemDtl.ItemID) " & _
                "                       , Convert(datetime,null) ), " & _
                " POTnARowID = ISNULL((Select Top 1 pRowID From POTnA " & _
                "               Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And ISNULL(gdActivity.numVal3,0) in (1) And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                "               Where POTnA.POItemDtlRowID = POItemDtl.pRowID),'')," & _
                " 'ZZZZZZ' As GTItemID, " & _
                " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt))) As DeliveryDt " & _
               " " & _
               " From POItemHdr " & _
               " Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID" & _
               " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
               " Inner Join ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
               " Left Join ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID " & _
               " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
               " Left Join SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
               " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
               " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
               " Left Join GenMst On GenMst.pGenRowID = POItemHdr.ColorID And GenMst.GenID = '010' " & _
               " Left Join GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
               " " & _
               " Where 1=1 "
                ' ===== Exclude if already added ====================================
                strQry &= " And Not Exists (Select 1 From GroupTestingItemHdr gtIH Where gtIH.POItemDtlID = POItemDtl.pRowID) "

                ' ===== Must contains GTF Activity ==================================
                strQry &= " /*And Exists(Select 1 As GTFActivity From POTnA " & _
                    "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.numVal10 > 0 " & _
                    "           Where POTnA.POItemDtlRowID = POItemDtl.pRowID)*/ "

                ' ===== Exclude if Any of GTF Activity Done =========================
                strQry &= " And Not Exists(Select 1 As GTFActivity From POTnA " & _
                    "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.numVal10 > 0 " & _
                    "           Where POTnA.POITemdtlRowID = POItemDtl.pRowID And ActualDt is not null)"

                ' ===== Must contain Test Report Activity ===========================
                strQry &= " And Exists(Select 1 As TestReportCount From POTnA " & _
                    "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.numVal3 = 1 " & _
                    "           Where POTnA.POITemdtlRowID = POItemDtl.pRowID And ActualDt is null And POTnA.recEnable = 1) "

                ' ===== Exclude if Test Report Valid ================================
                strQry &= " And Not Exists(Select Max(ValidUpto) From POTnATesting TR1 " & _
                    "           Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                    "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA1.ActivityID And gdActivity.numVal3 = 1 And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                    "           Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                    "           Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                    "           Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                    "           Where PO1.CustomerID = POHdr.CustomerID " & _
                    "           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                    "               And TR1.TestStatus <> 1 " & _
                    "               And Dtl1.ItemID = POItemDtl.ItemID " & _
                    "               And POTnA1.recEnable = 1" & _
                    "           Having Max(ValidUpto) >= ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt)))) "

                ' ===== Only Open POs ===============================================
                strQry &= " AND Convert(int,POHdr.Status) in (20," & IIf(IsPOApprovalEnabled, "70", "0") & ") And POItemHdr.Status <= 20 "

                ' ===== Same SKUs ===================================================
                strQry &= " AND DtlItm.pRowID in (Select POItemDtl.ItemID From GroupTestingItemHdr gtIH Inner Join POItemDtl On POItemDtl.pRowID = gtIH.POItemDtlID " & _
                    "                               Where gtIH.GroupID = '" & Trim(strGroupID) & "') "

                ' ===== Same Customer, Vendor =======================================
                If Not String.IsNullOrEmpty(dtHdr.Rows(0)("CustomerID")) Then strQry &= " And POHdr.CustomerID = '" & Trim(dtHdr.Rows(0)("CustomerID")) & "' "
                If Not String.IsNullOrEmpty(dtHdr.Rows(0)("VendorID")) Then strQry &= " And POHdr.VendorID = '" & Trim(dtHdr.Rows(0)("VendorID")) & "' "

                ' --------------------------------------------------------
            End If

            strQry &= " Order by GTItemID "

            ' Load Activity Details
            strQry &= "     " & Chr(253) & "        "
            strQry &= " Select actLog.pRowID, actLog.ActivityID, ISNULL(gdActivity.MainDescr,'') As ActivityDescr, POTnA.pRowID As TnAID, " & _
                " actLog.ActualDt, actLog.StartActualDt, t.EstimatedDt, t.StartEstimatedDt, actLog.Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                " IsTwoDateFormat = (Case ISNULL(gdActivity.numVal3,0) When 2 Then 1 Else 0 End), " & _
                " ISNULL(sh.UserName,'') As ResponsiblePerson, ISNULL(actLog.Remarks,'') As Remarks, ISNULL(gdActivity.numVal9,0) As BindDropDown, " & _
                " IsTestReport = Case When gdActivity.numVal3 In (1) Then 1 Else 0 End, " & _
                " ItemID = ISNULL((Select Top 1 POItemDtl.ItemID From GroupTestingItemHdr ih " & _
                "           Inner Join POItemDtl On POItemDtl.pRowID = ih.POItemDtlID" & _
                "           Where ih.GroupID = '" & strGroupID & "' Order by ih.pRowID),''), " & _
                " gdActivity.numVal10 As IsGTFActivity, " & _
                " " & _
                " IsSelf = Case When Exists(Select 1 From SubTeamHdr sd where sd.pRowID = POTnA.SubTeamID And sd.HeadUserID = '" & CommonFxn.User.ID & "') Then 1 Else 0 End, " & _
                " IsTeam = Case When " & _
                " 	            /*POHdr.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = POHdr.MRTeam And sd.UserID = '" & CommonFxn.User.ID & "') */" & _
                "	            POTnA.SubTeamID in (Select sd.SubTeamID From UserTeams sd Inner Join SubTeamHdr hd On hd.pRowID = sd.SubTeamID where /*sd.UserType = '03' And*/ sd.SubTeamID = POTnA.SubTeamID And sd.UserID = '" & CommonFxn.User.ID & "') " & _
                "	            /*Or POHdr.LRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '02' And sd.SubTeamID = POHdr.LRID And sd.UserID = '" & CommonFxn.User.ID & "') " & _
                "	            Or POHdr.QPAID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '04' And sd.SubTeamID = POHdr.QPAID And sd.UserID = '" & CommonFxn.User.ID & "') */" & _
                "           Then 1 Else 0 End" & _
                " " & _
                " From " & _
                " (     Select ActivityID, Max(POTnA.POItemDtlRowID) As POItemDtlRowID, Min(POTnA.EstimatedDt) As EstimatedDt, Min(POTnA.StartEstimatedDt) As StartEstimatedDt " & _
                "       From POTnA " & _
                "       Inner Join POItemDtl On POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                "       Inner Join GroupTestingItemHdr gtIH On gtIH.POItemDtlID = POItemDtl.pRowID " & _
                "       Inner Join GroupTestingHdr hdr On hdr.pRowID = gtIH.GroupID " & _
                "       Left Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.recEnable = 1 " & _
                "       Left Join GenMst gdCrActivity On gdCrActivity.pGenRowID = gdActivity.chrVal3" & _
                "       Where hdr.pRowID = '" & strGroupID & "' " & _
                "       And POTnA.recEnable = 1 And (gdActivity.numVal3 = 1 Or gdCrActivity.numVal3 = 1 ) " & _
                "       Group BY ActivityID " & _
                "   ) t  " & _
                " Inner Join GroupTestingLog actLog On actLog.ActivityID = t.ActivityID" & _
                " Inner Join POTnA On POTnA.ActivityID = actLog.ActivityID And POTnA.POItemDtlRowID = t.POItemDtlRowID " & _
                " Left Join SubTeamHeader sh On sh.pRowID = POTnA.SubTeamID " & _
                " Inner Join POItemDtl On POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join GenMst gdActivity On gdActivity.pGenRowID = actLog.ActivityID " & _
                " Left Join sysData22 sysStatus On Convert(tinyint,sysStatus.MainID) = actLog.Status And sysStatus.GenID = '102' " & _
                " Where actLog.GroupID = '" & strGroupID & "' And actLog.recEnable = 1 "

            strQry &= " Union "
            ' Load any activity which is added later in TnA (Not saved in GroupTestingLog)
            strQry &= " Select '' As pRowID, POTnA.ActivityID, ISNULL(gdActivity.MainDescr,'') As ActivityDescr, POTnA.pRowID As TnAID, " & _
              " POTnA.ActualDt, POTnA.StartActualDt, t.EstimatedDt, t.StartEstimatedDt, 0 As Status, '' As StatusDescr, " & _
              " IsTwoDateFormat = (Case ISNULL(gdActivity.numVal3,0) When 2 Then 1 Else 0 End), " & _
              " ISNULL(sh.UserName,'') As ResponsiblePerson, ISNULL(POTnA.Remarks,'') As Remarks, ISNULL(gdActivity.numVal9,0) As BindDropDown, " & _
              " IsTestReport = Case When gdActivity.numVal3 In (1) Then 1 Else 0 End, " & _
              " ItemID = ISNULL((Select Top 1 POItemDtl.ItemID From GroupTestingItemHdr ih " & _
              "           Inner Join POItemDtl On POItemDtl.pRowID = ih.POItemDtlID" & _
              "           Where ih.GroupID = '" & strGroupID & "' Order by ih.pRowID),''), " & _
              " gdActivity.numVal10 As IsGTFActivity, " & _
              " " & _
              " IsSelf = Case When Exists(Select 1 From SubTeamHdr sd where sd.pRowID = POTnA.SubTeamID And sd.HeadUserID = '" & CommonFxn.User.ID & "') Then 1 Else 0 End, " & _
              " IsTeam = Case When " & _
              " 	            /*POHdr.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = POHdr.MRTeam And sd.UserID = '" & CommonFxn.User.ID & "') */" & _
              "	            POTnA.SubTeamID in (Select sd.SubTeamID From UserTeams sd Inner Join SubTeamHdr hd On hd.pRowID = sd.SubTeamID where /*sd.UserType = '03' And*/ sd.SubTeamID = POTnA.SubTeamID And sd.UserID = '" & CommonFxn.User.ID & "') " & _
              "	            /*Or POHdr.LRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '02' And sd.SubTeamID = POHdr.LRID And sd.UserID = '" & CommonFxn.User.ID & "') " & _
              "	            Or POHdr.QPAID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '04' And sd.SubTeamID = POHdr.QPAID And sd.UserID = '" & CommonFxn.User.ID & "') */" & _
              "           Then 1 Else 0 End" & _
              " " & _
              " From ( " & _
              "     Select ActivityID, Max(POTnA.POItemDtlRowID) As POItemDtlRowID, Min(POTnA.EstimatedDt) As EstimatedDt, Min(POTnA.StartEstimatedDt) As StartEstimatedDt " & _
              "     From POTnA " & _
              "     Inner Join POItemDtl On POItemDtl.pRowID = POTnA.POItemDtlRowID" & _
              "     Inner Join GroupTestingItemHdr gtIH On gtIH.POItemDtlID = POItemDtl.pRowID" & _
              "     Inner Join GroupTestingHdr hdr On hdr.pRowID = gtIH.GroupID" & _
              "     Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.chrVal3 <> '' And gdActivity.recEnable = 1  " & _
              "     Inner Join GenMst gdCrActivity On gdCrActivity.pGenRowID = gdActivity.chrVal3 And gdCrActivity.numVal3 = 1" & _
              "     Where hdr.pRowID = '" & strGroupID & "' And POTnA.ActualDt Is Null And POTnA.recEnable = 1" & _
              "         And POTnA.ActivityID NOT IN (Select Distinct ActivityID From GroupTestingLog actLog Where actLog.GroupID = '" & strGroupID & "') " & _
              "     Group BY ActivityID " & _
              "     ) t " & _
              " Inner Join POTnA On POTnA.ActivityID = t.ActivityID And POTnA.POItemDtlRowID = t.POItemDtlRowID " & _
              " Left Join SubTeamHeader sh On sh.pRowID = POTnA.SubTeamID " & _
              " Inner Join POItemDtl On POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
              " Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
              " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
              " Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.chrVal3 <> '' And gdActivity.recEnable = 1 " & _
              " Inner Join GenMst gdCrActivity On gdCrActivity.pGenRowID = gdActivity.chrVal3 And gdCrActivity.numVal3 = 1 "
            strQry &= " Order by EstimatedDt, pRowID "

            ds = CommonFxn.GetData(strQry)
            dtDtl = ds.Tables(0)
            dtAct = ds.Tables(1)


            ' Load Test Report of First Item
            strQry = "" & _
                " Select * From " & _
                " ( Select Top 1 POItemDtl.ItemID, ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt))) As DelDate, " & _
                "" & _
                "   TestValidUpto = (Select Top 1 ValidUpto As TestValidUpto " & _
                "           From POTnATesting TR1 " & _
                "           Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA1.ActivityID And gdActivity.numVal3 = 1 " & _
                "                       And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                "           Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "           Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "           Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "           Where TR1.TestStatus <> 1 And PO1.CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                "           And Dtl1.ItemID = POItemDtl.ItemID " & _
                "           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' ", "") & _
                "           Order by ValidUpto Desc" & _
                "       )," & _
                "   pRowID = (Select Top 1 TR1.pRowID As TestValidUpto " & _
                "           From POTnATesting TR1 " & _
                "           Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA1.ActivityID And gdActivity.numVal3 = 1 " & _
                "                       And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                "           Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "           Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "           Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "           Where TR1.TestStatus <> 1 And PO1.CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                "           And Dtl1.ItemID = POItemDtl.ItemID " & _
                "           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' ", "") & _
                "           Order by ValidUpto Desc" & _
                "       )" & _
                "   From GroupTestingItemHdr itm " & _
                "   Inner Join POItemDtl On POItemDtl.pRowID = itm.POItemDtlID " & _
                "   Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                "   Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                "   Inner Join GroupTestingHdr hdr On hdr.pRowID = itm.GroupID " & _
                "   Where itm.GroupID = '" & Trim(strGroupID) & "' " & _
                "   Order by itm.pRowID " & _
                " ) t " & _
                " Where t.TestValidUpto <> '' "

            ds = CommonFxn.GetData(strQry)
            dtTR = ds.Tables(0)

            '---------------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Display "
        Protected Sub DisplayActivityDetails()
            Dim IsTwoDateFormat, blnReTest, blnAllowNext, IsGTFActivity, canEdit As Boolean
            'blnAllowNext = True

            Dim dtStatus As DataTable = FrontObject.FillSysData("102")
            Response.Write("<table width='100%' cellspacing='0' cellpadding='0'>")
            Response.Write("<tr class='silver questext Bold' height='25'><td colspan='6' class='NinePX BorderTopSilver BorderLeftSilver BorderRightSilver BorderBottomSilver'>&nbsp;Activity Details&nbsp;</td></tr>")
            Response.Write("<tr><td align='center' class='BorderBottomSilver' valign='middle'>")   ' Container Row

            Response.Write("<table width='80%' cellspacing='0' cellpadding='2'>")
            Response.Write("<tr style='width:30px;' height='25' class='silver'>")
            Response.Write("<td width='5%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2 Bold'>&nbsp;Sr. No.&nbsp;</td>")
            Response.Write("<td width='25%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2 Bold'>&nbsp;Activity&nbsp;</td>")
            Response.Write("<td width='10%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2 Bold'>&nbsp;Status&nbsp;</td>")
            Response.Write("<td width='10%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2 Bold'>&nbsp;Target Date&nbsp;</td>")
            Response.Write("<td width='10%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2 Bold'>&nbsp;Actual Date&nbsp;</td>")
            Response.Write("<td width='17%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2 Bold'>&nbsp;Responsible Person&nbsp;</td>")
            Response.Write("<td width='27%' nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2 Bold'>&nbsp;Remarks&nbsp;</td>")

            If blnNotApplicable Then
                Response.Write("<td width='1%'class='BorderLeftSilver BorderBottomSilver BorderRightSilver questext2 Bold' align='center' valign='middle'>&nbsp;Not Applicable&nbsp;&nbsp;")
                'If dtAct.Rows.Count > 1 Then
                '    Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemove','chk',this.checked,'hdCheckBoxCount',true)>")
                'End If
                Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtAct.Rows.Count & "' />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            ' ----- Print Item Detail -------------------------------------------
            For i = 0 To dtAct.Rows.Count - 1
                canEdit = Val(dtAct.Rows(i).Item("IsSelf")) > 0 OrElse Val(dtAct.Rows(i).Item("IsTeam")) > 0 OrElse CommonFxn.User.IsAdmin OrElse CommonFxn.User.IsSrMgmt
                IsGTFActivity = Val(dtAct.Rows(i).Item("IsGTFActivity")) > 0

                IsTwoDateFormat = Val(dtAct.Rows(i).Item("IsTwoDateFormat"))
                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td nowrap align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>" & i + 1 & "</td>")

                ' Activity
                Response.Write("<td nowrap align='left' valign='middle' class='BorderBottomSilver BorderLeftSilver questext2'>&nbsp;")
                Response.Write(dtAct.Rows(i).Item("ActivityDescr"))
                Response.Write("&nbsp;</td>")

                ' Status
                Response.Write("<td nowrap align='left' valign='middle' class='BorderBottomSilver BorderLeftSilver questext2'>&nbsp;")
                If Val(dtAct.Rows(i).Item("BindDropDown")) > 0 Then
                    Response.Write("<Select class='questext' id = 'cboStatus_" & i & "' " & IIf(canEdit, "", " disabled ") & " name = 'cboStatus_" & i & "' >")
                    Response.Write("<option value='0'>[Not Selected]" & "</option>")
                    For j = 0 To dtStatus.Rows.Count - 1
                        Response.Write("<option value='" & dtStatus.Rows(j).Item("SysID") & "' " & IIf(Val(dtStatus.Rows(j).Item("SysID")) = Val(dtAct.Rows(i).Item("Status")), "selected", "") & ">" & dtStatus.Rows(j).Item("SysDescr") & "</option>")
                        blnReTest = blnReTest OrElse Val(dtAct.Rows(i).Item("Status")) >= 30    'Retest required
                        'blnAllowNext = Not blnReTest  'InStr("_10_20_", "_" & Trim(dtAct.Rows(i).Item("Status")) & "_") > 0
                    Next
                    Response.Write("</Select>")
                End If
                Response.Write("</td>")

                ' Target Date
                Response.Write("<td nowrap align='left' class='BorderBottomSilver BorderLeftSilver'>")
                If IsTwoDateFormat Then Response.Write(FrontObject.GetC1DateTextHTML("txtStartTargetDt_" & i, "hdStartTargetDt_" & i, CommonFxn.DateCheck.DateToString(dtAct.Rows(i).Item("StartEstimatedDt")), , canEdit AndAlso IsDBNull(dtAct.Rows(i).Item("ActualDt")), True, , , "", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write(FrontObject.GetC1DateTextHTML("txtTargetDt_" & i, "hdTargetDt_" & i, CommonFxn.DateCheck.DateToString(dtAct.Rows(i).Item("EstimatedDt")), , canEdit AndAlso IsDBNull(dtAct.Rows(i).Item("ActualDt")), True, , , "", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")

                ' Actual Date
                Response.Write("<td nowrap align='left' valign='middle' class='BorderBottomSilver BorderLeftSilver'>")
                If IsTwoDateFormat Then Response.Write(FrontObject.GetC1DateTextHTML("txtStartActualDt_" & i, "hdStartActualDt_" & i, CommonFxn.DateCheck.DateToString(dtAct.Rows(i).Item("StartActualDt")), , canEdit, False, , , "", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write(FrontObject.GetC1DateTextHTML("txtActualDt_" & i, "hdActualDt_" & i, CommonFxn.DateCheck.DateToString(dtAct.Rows(i).Item("ActualDt")), , canEdit, False, , , "", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")

                ' Responsible Person
                Response.Write("<td nowrap align='left' valign='middle' class='BorderBottomSilver BorderLeftSilver questext2'>&nbsp;")
                Response.Write(dtAct.Rows(i).Item("ResponsiblePerson"))
                Response.Write("&nbsp;</td>")

                ' Remark
                Response.Write("<td nowrap align='left' valign='middle' class='BorderBottomSilver BorderLeftSilver questext2'>")
                If Val(dtAct.Rows(i).Item("IsTestReport")) > 0 Then
                    Response.Write("&nbsp;Test Report:&nbsp;")
                    If dtTR.Rows.Count > 0 AndAlso Not IsDBNull(dtTR.Rows(0)("TestValidUpto")) Then
                        Response.Write("<a class='" & IIf(DateTime.Compare(dtTR.Rows(0).Item("TestValidUpto"), dtTR.Rows(0).Item("DelDate")) >= 0, "AncHomePage", "ErrorMessage Bold") & "' href='javascript:jsCallMasterForm(" & Chr(34) & "TESTRA" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POTnARowID") & Chr(34) & "," & Chr(34) & "301016000" & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ")' >")
                        Response.Write("Valid Till: " & CommonFxn.DateCheck.DateToString(dtTR.Rows(0).Item("TestValidUpto")) & "</a>")
                    Else
                        Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "TESTRA" & Chr(34) & "," & Chr(34) & dtDtl.Rows(0).Item("POTnARowID") & Chr(34) & "," & Chr(34) & "301016000" & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ")' >None</a>")
                    End If
                    Response.Write("</br>")
                End If
                Response.Write("&nbsp;<input type='text' id='txtRemark_" & i & "' name='txtRemark_" & i & "' value='" & dtAct.Rows(i).Item("Remarks") & "' maxlength='2000' class = 'InputBorder questext2' " & IIf(canEdit, "", " readonly ") & " style='Width:95%; background-color:transparent'/>")
                Response.Write("&nbsp;</td>")

                If blnNotApplicable Then
                    '--- Not Applicable Checkbox -------------------------------
                    Response.Write("<td align='center' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver XXSmall'>")
                    Response.Write("<input type=checkbox id='chkRemove_" & i & "' name='chkRemove_" & i & "' " & IIf(Not IsDBNull(dtAct.Rows(i).Item("ActualDt")) OrElse dtAct.Rows(i).Item("IsTestReport") > 0, " disabled ", "") & " value = '0' onclick=javascript:this.value=(this.checked?1:0);>")
                    Response.Write("</td>")
                End If

                Response.Write("</tr>")
                ' ---------------------------------------------------------------   
            Next
            Response.Write("<tr><td align='left' colspan='4' style='color:#f03817;' class='questext2 NinePX'>")
            If Val(dtHdr.Rows(0).Item("ReTestCount")) > 0 Then
                Response.Write("Failed&nbsp;" & Val(dtHdr.Rows(0).Item("ReTestCount")) & "&nbsp;time(s)")
            End If
            Response.Write("</td>")
            Response.Write("<td align='right' colspan='4' class='NinePX'>")

            If Val(dtHdr.Rows(0).Item("Status")) = 0 AndAlso dtAct.Rows.Count > 0 Then   ' Display only if Group Testing is open
                If blnReTest Then
                    Response.Write("<input type='button' id='btnReTest' name='btnReTest' value='Revise Target' onclick='javascript:SetAttributeByID(" & Chr(34) & "btnReGenerate" & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & "click" & Chr(34) & ")'" & _
                                         " class='InputButtonBorder XXSmall' style='WIDTH: 85px; HEIGHT: 20px' />&nbsp;")
                End If
                Response.Write("<input type='button' id='btnSave' name='btnSave' value='Save' onclick='javascript:CallSubmit()' " & _
                                     " class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />&nbsp;")
            End If
            Response.Write("</td></tr>")
            Response.Write("</table>")

            Response.Write("</td></tr>")    ' Container Row
            Response.Write("</table>")

        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strNewID As String
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            For i = 0 To dtAct.Rows.Count - 1
                If Trim(dtAct.Rows(i).Item("pRowID")) = "" Then
                    strNewID = CommonFxn.GenerateNewID("GroupTestingLog")
                    strQry = " Insert into GroupTestingLog (pRowID, LocID, GroupID, ActivityID, StartActualDt, ActualDt, EstimatedDt, StartEstimatedDt, Remarks, Status, recUser, recAddUser) " & _
                        " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strGroupID & "'," & _
                        " '" & Trim(dtAct.Rows(i).Item("ActivityID")) & "', " & _
                        " " & IIf(String.IsNullOrEmpty(Request("hdActualDt_" & i)), "NULL", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdActualDt_" & i))) & ", " & _
                        " " & IIf(String.IsNullOrEmpty(Request("hdActualDt_" & i)), "NULL", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdActualDt_" & i))) & ", " & _
                        " " & IIf(String.IsNullOrEmpty(Request("hdTargetDt_" & i)), "NULL", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdTargetDt_" & i))) & ", " & _
                        " " & IIf(String.IsNullOrEmpty(Request("hdStartTargetDt_" & i)), "NULL", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdStartTargetDt_" & i))) & ", " & _
                        " " & IIf(String.IsNullOrEmpty(Request("txtRemark_" & i)), "NULL", "'" & Replace(Request("txtRemark_" & i), "'", "''") & "'") & "," & _
                        " " & IIf(String.IsNullOrEmpty(Request("cboStatus_" & i)), 0, Val(Request("cboStatus_" & i))) & "," & _
                        " '" & CommonFxn.User.ID & "'," & _
                        " '" & CommonFxn.User.ID & "' ) "
                Else
                    ' Update Activity Log
                    strQry = "Update GroupTestingLog Set " & _
                        " StartEstimatedDt = " & IIf(String.IsNullOrEmpty(Request("hdStartTargetDt_" & i)), "StartEstimatedDt", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdStartTargetDt_" & i))) & ", " & _
                        " EstimatedDt = " & IIf(String.IsNullOrEmpty(Request("hdTargetDt_" & i)), "EstimatedDt", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdTargetDt_" & i))) & ", " & _
                        " " & _
                        " StartActualDt = " & IIf(String.IsNullOrEmpty(Request("hdActualDt_" & i)), "NULL", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdActualDt_" & i))) & ", " & _
                        " ActualDt = " & IIf(String.IsNullOrEmpty(Request("hdActualDt_" & i)), "NULL", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdActualDt_" & i))) & ", " & _
                        " " & _
                        " Remarks = " & IIf(String.IsNullOrEmpty(Request("txtRemark_" & i)), "NULL", "'" & Replace(Request("txtRemark_" & i), "'", "''") & "'") & "," & _
                        " Status = " & IIf(String.IsNullOrEmpty(Request("cboStatus_" & i)), 0, Val(Request("cboStatus_" & i))) & "," & _
                        " " & _
                        " recDt = getDate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " " & _
                        " Where pRowID = '" & Trim(dtAct.Rows(i).Item("pRowID")) & "' "
                End If


                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update Activity Log!")
                    Exit Sub
                End If

                ' Update POTnA for each PO Item
                For j = 0 To dtDtl.Rows.Count - 1
                    If Trim(dtDtl.Rows(j)("GTItemID")) <> "ZZZZZZ" Then 'ZZZZZZ = (new item)
                        strQry = "Update POTnA Set " & _
                            " /*StartEstimatedDt = " & IIf(String.IsNullOrEmpty(Request("hdStartTargetDt_" & i)), "StartEstimatedDt", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdStartTargetDt_" & i))) & ", " & _
                            " EstimatedDt = " & IIf(String.IsNullOrEmpty(Request("hdTargetDt_" & i)), "EstimatedDt", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdTargetDt_" & i))) & ", " & _
                            " */" & _
                            " StartActualDt = " & IIf(String.IsNullOrEmpty(Request("hdActualDt_" & i)), "NULL", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdActualDt_" & i))) & ", " & _
                            " ActualDt = " & IIf(String.IsNullOrEmpty(Request("hdActualDt_" & i)), "NULL", CommonFxn.DateCheck.GetStr2DateToSave(Request("hdActualDt_" & i))) & ", " & _
                            " " & _
                            " Remarks = '" & IIf(String.IsNullOrEmpty(Request("txtRemark_" & i)), "", Replace(Request("txtRemark_" & i), "'", "''")) & "'," & _
                            " " & _
                            " recDt = getDate(), recUser='" & CommonFxn.User.ID & "', " & _
                            " recEnable = " & IIf(Val(Request("chkRemove_" & i)) = 1, 0, " recEnable ") & _
                            " " & _
                            " Where ActivityID = '" & Trim(dtAct.Rows(i).Item("ActivityID")) & "' And POItemDtlRowID = '" & Trim(dtDtl.Rows(j).Item("POItemDtlID")) & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update PO TnA!")
                            Exit Sub
                        End If
                    End If

                Next
            Next

            If Not UpdateTestReportFile() Then Exit Sub
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")

            LoadDataTables()
            ErrorCode2Msg("")
            blnRefreshParent = True
        End Sub

        Protected Sub btnReGenerate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnReGenerate.ServerClick
            Dim strQry, strNewID As String
            Dim dtEstimatedDt, dtStartEstimatedDt As Date

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            For i = 0 To dtAct.Rows.Count - 1

                ' Do not re-generate GTF Activities
                If Val(dtAct.Rows(i).Item("IsGTFActivity")) > 0 Then Continue For

                If Not IsDBNull(dtAct.Rows(i).Item("StartEstimatedDt")) Then
                    dtStartEstimatedDt = dtAct.Rows(i).Item("StartEstimatedDt")
                End If

                dtEstimatedDt = dtAct.Rows(i).Item("EstimatedDt")

                ' Update Activity Log Set recEnable = false
                strQry = "Update GroupTestingLog Set " & _
                    " recDt = getDate(), recUser = '" & CommonFxn.User.ID & "', recEnable = 0 " & _
                    " " & _
                    " Where pRowID = '" & Trim(dtAct.Rows(i).Item("pRowID")) & "' "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Generate Activity Log!")
                    Exit Sub
                End If

                ' Insert New Log Activity
                strNewID = CommonFxn.GenerateNewID("GroupTestingLog")
                strQry = " Insert into GroupTestingLog (pRowID, LocID, GroupID, StartEstimatedDt, EstimatedDt, ActivityID, recUser, recAddUser) " & _
                    " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strGroupID & "'," & _
                    " " & IIf(Not IsDBNull(dtAct.Rows(i).Item("StartEstimatedDt")), CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtStartEstimatedDt.AddDays(7))), "NULL") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEstimatedDt.AddDays(7))) & ", " & _
                    " '" & Trim(dtAct.Rows(i).Item("ActivityID")) & "', " & _
                    " '" & CommonFxn.User.ID & "'," & _
                    " '" & CommonFxn.User.ID & "' ) "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Generate Activity Log!")
                    Exit Sub
                End If
            Next
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")

            LoadDataTables()
            ErrorCode2Msg("")
        End Sub

        Protected Sub btnClose_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick
            Dim strQry As String

            ' Update Status
            strQry = "Update GroupTestingHdr Set " & _
                " recDt = getDate(), recUser = '" & CommonFxn.User.ID & "', Status = 65 " & _
                " " & _
                " Where pRowID = '" & Trim(strGroupID) & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not Clos Group Testing!")
                Exit Sub
            End If

            LoadDataTables()
            ErrorCode2Msg("")
        End Sub

        Private Function UpdateTestReportFile() As Boolean
            Dim sNewID, strDestFile, strSourceFile As String
            strQry = ""
            Dim dsTemp As DataSet
            Dim dtTemp As DataTable
            Dim dr() As DataRow

            ' Test Report not Uploaded for First Item
            If dtTR.Rows.Count < 1 Then Return True

            strQry = "Select TestRemarks, FileExtn, TestReportName, TestStatus, TestDt, ValidUpto, recAddDt, ISNULL(FilePathID,'') As FilePathID " & _
                " From POTnATesting Where pRowID = '" & Trim(dtTR.Rows(0).Item("pRowID")) & "'"
            dsTemp = CommonFxn.GetData(strQry)

            ' Test Report not Uploaded for First Item
            If dsTemp.Tables(0).Rows.Count < 1 Then Return True

            ' if Test Report uploaded before this Group Testing, no need to update Test Report
            If DateTime.Compare(dsTemp.Tables(0).Rows(0).Item("recAddDt"), dtHdr.Rows(0).Item("recAddDt")) < 0 Then Return True

            ' Pick all the Unique ItemID for which test Report to be uploaded
            dtDtl.DefaultView.Sort = "GTItemID"
            dtTemp = dtDtl.DefaultView.ToTable(True, "ItemID")

            For i = 1 To dtTemp.Rows.Count - 1  ' skip first Item (i=1), test report already uploaded for first item
                dr = dtDtl.Select("ItemID = '" & dtTemp.Rows(i).Item("ItemID") & "' And GTItemID <> 'ZZZZZZ'", "DeliveryDt ASC")
                If dr.Length < 1 Then Continue For
                If DateTime.Compare(dr(0).Item("DeliveryDt"), dsTemp.Tables(0).Rows(0).Item("ValidUpto")) < 0 AndAlso _
                    (IsDBNull(dr(0).Item("TestValidUpto")) OrElse DateTime.Compare(dr(0).Item("TestValidUpto"), dtTR.Rows(0).Item("TestValidUpto")) < 0) Then

                    sNewID = CommonFxn.GenerateNewID("POTnATesting")
                    strQry = " Insert Into POTnATesting ( pRowID, LocID, POTnARowID, TestDt, ValidUpto, " & _
                        " TestStatus, TestReportName, TestRemarks, FileExtn, recUser, recAddUser, FilePathID) " & _
                        " Values ( '" & sNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(dr(0).Item("POTnARowID")) & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsTemp.Tables(0).Rows(0).Item("TestDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsTemp.Tables(0).Rows(0).Item("ValidUpto"))) & ", " & _
                        " " & dsTemp.Tables(0).Rows(0).Item("TestStatus") & ", " & _
                        " '" & Replace(dsTemp.Tables(0).Rows(0).Item("TestReportName"), "'", "''") & "', " & _
                        " '" & Replace(dsTemp.Tables(0).Rows(0).Item("TestRemarks"), "'", "''") & "', " & _
                        " '" & Trim(dsTemp.Tables(0).Rows(0).Item("FileExtn")) & "', " & _
                        " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "'," & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & ")"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Update Test Report Details!")
                        Return False
                    End If

                    ' ----- Copy File -------------------------------------------
                    strSourceFile = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(dsTemp.Tables(0).Rows(0).Item("FilePathID"))) & "TestReport\"
                    strDestFile = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(CommonFxn.AlternateFilePathToken)) & "TestReport\" & sNewID & "." & Trim(dsTemp.Tables(0).Rows(0).Item("FileExtn"))
                    strSourceFile = strSourceFile & Trim(dtTR.Rows(0).Item("pRowID")) & "." & Trim(dsTemp.Tables(0).Rows(0).Item("FileExtn"))
                    Try
                        If File.Exists(strSourceFile) Then
                            File.Copy(strSourceFile, strDestFile, True)
                        End If
                    Catch ex As Exception
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("File copy failed. " & ex.Message)
                        Return False
                    End Try
                    ' -----------------------------------------------------------
                End If
            Next
            Return True
        End Function

        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            For i = 0 To dtDtl.Rows.Count - 1
                If Val(Request("chkRem_" & i)) > 0 AndAlso Trim(dtDtl.Rows(i)("GTItemID")) <> "ZZZZZZ" Then

                    strQry = "Delete From GroupTestingItemHdr Where pRowID = '" & Trim(Request("hdItemID_" & i)) & "'"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Delete selected Items!")
                        Exit Sub
                    End If

                    ' ----- Undo All Test Report related activities in TnA ------
                    strQry = "Update POTnA Set ActualDt = NULL, recDt = getDate(), recUser = '" & CommonFxn.User.ID & "'" & _
                        " From POTnA " & _
                        " Where POTnA.POItemDtlRowID = '" & Trim(Request("hdPOItemDtlID_" & i)) & "' " & _
                        "       And POTnA.ActivityID in (Select Distinct actLog.ActivityID From GroupTestingLog actLog Where actLog.GroupID = '" & strGroupID & "')"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Delete selected Items!")
                        Exit Sub
                    End If
                    ' -----------------------------------------------------------

                End If
            Next


            ' ----- Remove All Activities if no item left -----------------------
            strQry = "Select Count(*) As ItemCount From GroupTestingItemHdr Where GroupID = '" & strGroupID & "'"
            ds = CommonFxn.GetData(strQry)

            If Val(ds.Tables(0).Rows(0).Item("ItemCount")) < 1 Then
                strQry = "Delete From GroupTestingLog Where GroupID = '" & strGroupID & "'"

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Delete selected Items!")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------

            CommonFxn.ExecuteQuery("COMMIT TRAN")

            LoadDataTables()
            ErrorCode2Msg("")
            blnRefreshParent = True
        End Sub

        Protected Sub btnRefresh_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRefreshFromChild.ServerClick
            blnRefreshParent = True
            'Update Dates in TnA if any Po Item Added later
            If (Not String.IsNullOrEmpty(strGroupID)) Then
                btnUpdate_ServerClick(Me.btnUpdate, e)
            End If
        End Sub

        Protected Sub btnSaveItem_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSaveItem.ServerClick
            Dim strNewID, sQry As String
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            For i = 0 To dtDtl.Rows.Count - 1
                If Val(Request("chkRem_" & i)) > 0 AndAlso Trim(dtDtl.Rows(i)("GTItemID")) = "ZZZZZZ" Then

                    strNewID = CommonFxn.GenerateNewID("GroupTestingItemHdr")
                    sQry = " Insert into GroupTestingItemHdr (pRowID, LocID, GroupID, POItemDtlID, recUser, recAddUser) " & _
                        " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strGroupID & "'," & _
                        " '" & Trim(dtDtl.Rows(i)("POItemDtlID")) & "', " & _
                        " '" & CommonFxn.User.ID & "'," & _
                        " '" & CommonFxn.User.ID & "' ) "

                    If CommonFxn.ExecuteQuery(sQry, strNewID, "Insertion", "GroupTestingItemHdr") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Add selected Items!")
                        Exit Sub
                    End If
                    dtDtl.Rows(i)("GTItemID") = strNewID
                    ' -----------------------------------------------------------

                End If
            Next

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ErrorCode2Msg("")
            'LoadDataTables()

            ' Save Additional Activities and POTnA dates of newly added items
            If (Not String.IsNullOrEmpty(strGroupID)) Then
                btnUpdate_ServerClick(Me.btnUpdate, e)
            End If

            blnRefreshParent = True
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.VendorRatingEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files ---------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('VENDORRATINGENTRY', VendorRatingEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ' ---- Save Values ------------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   SetAttributeByID('btnUpdate','','click');" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------
            sbScript.Append("function RemoveItem(isSave) {" & vbNewLine)
            sbScript.Append("   for(var i=0; i< hdItemCount.value; i++){" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRem_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           if(isSave == 1)" & vbNewLine)
            sbScript.Append("               SetAttributeByID('" & btnSaveItem.ClientID & "', '', 'click', ''); " & vbNewLine)
            sbScript.Append("           else" & vbNewLine)
            sbScript.Append("               SetAttributeByID('" & btnRemove.ClientID & "', '', 'click', ''); " & vbNewLine)
            sbScript.Append("           return true;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   alert('Please select atleast One Item.');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ---- On Page Load -----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(720, 560, true);" & vbNewLine)
            End If
            If blnRefreshParent Then
                sbScript.Append(" SetParentAttributeByID('btnPageReload','','click',''); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
