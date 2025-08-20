Namespace BuyerEaseBH

    Partial Class InspectionEntryDefectPoints
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public dtHdr, dtAuditWorksheet, dtDefects, dtDefectCount As DataTable
        Public strOptionID, strInspectionID, strPOItemID As String
        Public intMode, intDefectListType, intDefectivePieceNo, intSrNo, intAvailableQty, intSaveSuccess, intRefresh As Integer

        Public strSRID, strQLID, strAuditLog, strQry As String
        Public blnCheckList As Boolean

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
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(InspectionEntryDefectPoints))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strInspectionID = Trim(Request("pRowID"))
            strPOItemID = Trim(Request("POItemID"))
            intAvailableQty = Val(Request("AvailableQty"))
            intDefectListType = Val(Request("DefectListType"))
            intRefresh = Val(Request("hdRefresh"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return InspectionEntryDefectPoints_Save()")
            Me.Title = Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection No. " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3)

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            '-------- Load Header ---------------------------------------------
            strQry = " Select QRHdr.pRowID, QRHdr.POType, QRHdr.InspectionDt, QRHdr.AQLFormula, QRHdr.DefectListType, " & _
                " ISNULL(QRHdr.Status, '') as StatusID, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                " QRHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(QRHdr.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " QRHdr.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(VenAddr.Address,'') As venCorpAddress," & _
                " QRHdr.QRID, ISNULL(shQR.UserName,'') As QR, " & _
                " QRHdr.InspectorID, ISNULL(sh.UserName,'') As InspectorName, ISNULL(sh.UserName,'') As Inspector, " & _
                " ISNULL(QRHdr.InspectionLevel, '') as InspectionLevelID, " & _
                " InspectionLvlDescr = (Case ISNULL(InsLvl.InspAbbrv,'') When '' Then ISNULL(InsLvl.InspDescr,'') Else ISNULL(InsLvl.InspAbbrv,'') End), " & _
                " ISNULL(QRHdr.QLMajor,'') as QLMajorID, ISNULL(QLMajor.QualityLevel,'') As QualityMajorDescr, " & _
                " ISNULL(QRHdr.QLMinor, '') as QLMinorID, ISNULL(QLMinor.QualityLevel,'') As QualityMinorDescr, " & _
                " ISNULL(QRHdr.ActivityID, '')  as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " ISNULL(QRItemDtl.pRowID,'') As QrItemDtlRowID, " & _
                " ISNULL(QRItemDtl.QualityDefectHdrID,'') As QualityDefectHdrID, " & _
                " ISNULL(QRItemDtl.SampleRqstHdrlRowID,'') As SampleRqstHdrlRowID, " & _
                " ISNULL(QRItemDtl.POItemDtlRowID,'') as POItemDtlRowID, " & _
                " QRItemDtl.CriticalDefectsAllowed, QRItemDtl.MajorDefectsAllowed, QRItemDtl.MinorDefectsAllowed, " & _
                " ISNULL(Hdr.ColorID,''), ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(Dtl.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.pRowID,'') As POID, " & _
                " ISNULL(PO.OrderType,0) As OrderType, ISNULL(PO.Status,'00') As POStatus, ISNULL(Hdr.Status,0) As POItemStatus, " & _
                " PO.ReciptDate, PO.BuyerPODt, Hdr.DeliveryDt, Hdr.ConfirmDelDt, Hdr.ExFactory, POTnA.EstimatedDt, " & _
                " ISNULL(Hdr.pRowID,'') as POHdrRowID, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                " ISNULL(Dtl.pRowID,'') as PODtlRowID, ISNULL(Dtl.ItemID,'') as ItemID, Dtl.OrderQty, " & _
                " ISNULL(DtlItm.ItemNo,'') As ItemNo, DtlItm.ProdID, ISNULL(gdProduct.MainDescr,'') As Product, " & _
                " ISNULL(gdProduct.chrVal3,'') As ProdSubCatgID, ISNULL(gdSCatg.chrVal1,'') As ProdCatgID, " & _
                " ISNULL((Select Min(Case When UserTeams.UserType = '03' Or UserTeams.UserType = '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.SubTeamID in (PO.TeamID, PO.MRTeam, ISNULL(PO.QRID, ''), ISNULL(PO.QPAID,''), ISNULL(PO.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode " & _
                " From QRFeedbackhdr QRHdr " & _
                " Inner Join QRPOItemDtl QRItemDtl on QRItemDtl.QRHdrId = QRHdr.pRowID And QRItemDtl.pRowID ='" & strPOItemID & "' " & _
                " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Left Join AssoHeader Co On Co.pRowID = QRHdr.CompanyID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " Left Join AssoAddress VenAddr On VenAddr.pRowID = QRHdr.VendorAddress and AssoMainID='02'" & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " Left join SubTeamDetail sh ON sh.pRowID = QRHdr.InspectorID " & _
                " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " Left Join POItemDtl Dtl on Dtl.pRowID = QRItemDtl.POItemDtlRowID " & _
                " Left Join POItemHdr Hdr on Hdr.pRowID = Dtl.PoItemHdrID  " & _
                " Left Join POHDR PO on PO.pRowID = Hdr.POID  " & _
                " Left Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
                " Left join gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
                " Left Join GenMst gdSCatg on gdSCatg.pGenRowID = gdProduct.chrVal3 " & _
                " Left Join InsplvlHdr InsLvl On InsLvl.pRowID = QRHdr.InspectionLevel " & _
                " Left Join QualityLevel QLMajor On QLMajor.pRowID = QRHdr.QLMajor " & _
                " Left Join QualityLevel QLMinor On QLMinor.pRowID = QRHdr.QLMInor " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityID " & _
                " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                " Left join GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                " Where QRHdr.pRowID = '" & strInspectionID & "' "
            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            '---- End - Load Header -------------------------------------------

            '---- Initialize Variables ----------------------------------------
            '' 0~Piece wise|1~Defect List|2~Check List|3~Defect List with Optional Details|4~Check List with Optional Details
            intDefectListType = Val(dtHdr.Rows(0).Item("DefectListType"))
            blnCheckList = intDefectListType > 2
            intDefectListType = IIf(intDefectListType = 2 Or intDefectListType = 4, 2, 1)
            '---- End - Load Header -------------------------------------------

            '---- Set Mode ----------------------------------------------------
            If Val(dtHdr.Rows(0).Item("StatusID")) = 20 Or Val(dtHdr.Rows(0).Item("StatusID")) >= 40 _
                    Or Val(dtHdr.Rows(0).Item("TeamMode")) > 0 Then       ' Accepted, Rejected
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If
            '------------------------------------------------------------------

            '---- Load Defect List --------------------------------------------
            LoadDefectList()
            '------------------------------------------------------------------

            btnUpdate.Visible = intMode > 0
            Return True
        End Function
        Private Sub LoadDefectList()
            ' ======================= Load Defect List ===================================================
            '----- Saved Defect Points ----------------------------------------
            strQry = " Select ISNULL(QRD.pRowID,'') As pRowID, CONVERT(varchar(10),ISNULL(DM.pRowID,'')) As DefectID, " & _
                "       ISNULL(DM.Code,'') As DefectCode, ISNULL(DM.DefectName,ISNULL(QRD.DefectName,'')) As DefectName, " & _
                "       ISNULL(DM.DCLTypeID,ISNULL(QRD.DCLTypeID,'')) As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, ISNULL(gdDCLType.numVal1,0) As DCLTypeSeq, " & _
                "       ISNULL(QRD.DefectComments,'') As DefectComments, " & _
                " " & _
                "   ISNULL(QRD.CriticalDefect,0) As CriticalDefect, ISNULL(QRD.MajorDefect,0) As MajorDefect, ISNULL(QRD.MinorDefect,0) As MinorDefect, " & _
                "   (ISNULL(QRD.CriticalDefect,0)+ISNULL(QRD.MajorDefect,0)+ISNULL(QRD.MinorDefect,0)) As TotalDefects, " & _
                " " & _
                "   ISNULL(QRD.CriticalType, DM.ChkCritical) As CriticalType, ISNULL(QRD.MajorType, DM.ChkMajor) As MajorType, ISNULL(QRD.MinorType, DM.ChkMinor) As MinorType, " & _
                "   " & _
                "   CONVERT(varchar(10), ISNULL(QRD.SampleRqstCriticalRowID,'')) As SampleRqstCriticalRowID, CONVERT(varchar(10), ISNULL(QRD.POItemHdrCriticalRowID,'')) As POItemHdrCriticalRowID, " & _
                "   CONVERT(varchar(MAX), '') As DefectMessage, 0 As recDirty, 0 As RemoveFlag " & _
                " " & _
                " From QRAuditBatchDetails QRD " & _
                " LEFT JOIN DefectMaster DM on DM.pRowID = Qrd.DefectID " & _
                " LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = ISNULL(DM.DCLTypeID,QRD.DCLTypeID) " & _
                " Where QRD.QRPOItemDtlRowID = '" & strPOItemID & "' AND QRD.SampleRqstCriticalRowID is null AND QRD.POItemHdrCriticalRowID is null "
            '------------------------------------------------------------------

            '----- Load Remaining Defects From Master -------------------------
            If intDefectListType = 2 Then
                strQry &= "                     UNION                   " & _
                    " Select  CONVERT(varchar(10),'') As pRowID, CONVERT(varchar(10),ISNULL(DM.pRowID,'')) As DefectID, " & _
                    "       ISNULL(DM.Code,'') As DefectCode, ISNULL(DM.DefectName,'') As DefectName, " & _
                    "       ISNULL(DM.DCLTypeID,'') As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, ISNULL(gdDCLType.numVal1,0) As DCLTypeSeq, " & _
                    "       '' As DefectComments, " & _
                    " " & _
                    "   0 As CriticalDefect, 0 As MajorDefect, 0 As MinorDefect, 0 As TotalDefects, " & _
                    " " & _
                    "   ISNULL(DM.ChkCritical, 0) As CriticalType, ISNULL(DM.ChkMajor, 0) As MajorType, ISNULL(DM.ChkMinor,0) As MinorType, " & _
                    "   " & _
                    "   CONVERT(varchar(10), '') As SampleRqstCriticalRowID, CONVERT(varchar(10), '') As POItemHdrCriticalRowID, " & _
                    "   CONVERT(varchar(MAX), '') As DefectMessage, 0 As recDirty, 0 As RemoveFlag " & _
                    "   From DefectMaster DM " & _
                    " LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = DM.DCLTypeID " & _
                    "   WHERE DM.recEnable = 1 "

                '' Applicable for Inspection Stage
                strQry &= " And (CONVERT(BIGINT,Substring(DM.InspectionStage,1,12)) < 1 " & _
                    " OR CONVERT(BIGINT,Substring(DM.InspectionStage," & Val(Mid(Trim(dtHdr.Rows(0).Item("ActivityID")), 5, 6)) & ",1)) > 0) "

                '' Applicable for the Product
                strQry &= " And DM.pRowID in (Select DAM.DefectID From DefectApplicableMatrix DAM " & _
                    "                               Where (DAM.DefectID = DM.pRowID And DAM.recEnable = 1) " & _
                    "                                   And DAM.CategoryID = '" & Trim(dtHdr.Rows(0).Item("ProdCatgID")) & "'  " & _
                    "	                                And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" & Trim(dtHdr.Rows(0).Item("ProdSubCatgID")) & "')  " & _
                    "	                                And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" & Trim(dtHdr.Rows(0).Item("ProdID")) & "') " & _
                    "                       )  "

                '' Not Already in this Report
                strQry &= " And DM.pRowID NOT in (Select QRD.DefectID From QRAuditBatchDetails QRD " & _
                    "                               Where Qrd.DefectID = DM.pRowID AND ISNULL(QRD.DefectID,'') <> '' " & _
                    "                                   And QRD.QRPOItemDtlRowID = '" & strPOItemID & "' " & _
                    "                       )  "
            End If
            '------------------------------------------------------------------

            '----- Load Sampling Inspection Instructions ----------------------
            strQry &= "                     UNION                   " & _
                " SELECT ISNULL(QRD.pRowID,'') As pRowID, CONVERT(varchar(10), '') As DefectID, 'SR' As DefectCode, " & _
                "       ISNULL(QDT.DefectDescr, ISNULL(QRD.DefectName,'')) As DefectName, " & _
                "       '' As DCLTypeID,  '[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")), "'", "''") & "]' As DCLTypeDs, " & _
                "       -2 As DCLTypeSeq, ISNULL(QRD.DefectComments,'') As DefectComments, " & _
                " " & _
                "   ISNULL(QRD.CriticalDefect,0) As CriticalDefect, ISNULL(QRD.MajorDefect,0) As MajorDefect, ISNULL(QRD.MinorDefect,0) As MinorDefect, " & _
                "   (ISNULL(QRD.CriticalDefect,0)+ISNULL(Qrd.MajorDefect,0)+ISNULL(Qrd.MinorDefect,0)) As TotalDefects, " & _
                "   " & _
                "   QDT.IsCritical As CriticalType, QDT.IsMajor As MajorType, QDT.IsMinor As MinorType, " & _
                "   " & _
                "   CONVERT(varchar(10), ISNULL(QDT.pRowID,'')) As SampleRqstCriticalRowID, CONVERT(varchar(10), ISNULL(QRD.POItemHdrCriticalRowID,'')) As POItemHdrCriticalRowID, " & _
                "   CONVERT(varchar(MAX), '') As DefectMessage, 0 As recDirty, 0 As RemoveFlag" & _
              " FROM SampleRqstCritical QDT " & _
              " " & IIf(intMode > 0, "LEFT", "INNER") & " JOIN QRAuditBatchDetails QRD On QRD.QRPOItemDtlRowID = '" & strPOItemID & "' " & _
              " 	        And QRD.SampleRqstCriticalRowID = QDT.pRowID AND ISNULL(QRD.DefectID,'') = '' " & _
              " WHERE QDT.SRID = '" & Trim(dtHdr.Rows(0).Item("SampleRqstHdrlRowID")) & "'"
            strQry &= " AND ISNULL(QDT.ActivityID,'') = '" & Trim(dtHdr.Rows(0).Item("ActivityID")) & "' "
            '------------------------------------------------------------------

            '----- Load Purchase Order Inspection Instructions ----------------
            strQry &= "                     UNION                   " & _
                " SELECT ISNULL(QRD.pRowID,'') As pRowID, CONVERT(varchar(10), '') As DefectID, '" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02")), "'", "''") & "' As DefectCode, " & _
                "       ISNULL(QDT.DefectDescr, ISNULL(QRD.DefectName,'')) As DefectName, " & _
                "       '' As DCLTypeID,  '[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")), "'", "''") & "]' As DCLTypeDs, " & _
                "       -2 As DCLTypeSeq, ISNULL(QRD.DefectComments,'') As DefectComments, " & _
                " " & _
                "   ISNULL(QRD.CriticalDefect,0) As CriticalDefect, ISNULL(QRD.MajorDefect,0) As MajorDefect, ISNULL(QRD.MinorDefect,0) As MinorDefect, " & _
                "   (ISNULL(QRD.CriticalDefect,0)+ISNULL(Qrd.MajorDefect,0)+ISNULL(Qrd.MinorDefect,0)) As TotalDefects, " & _
                "   " & _
                "   QDT.IsCritical As CriticalType, QDT.IsMajor As MajorType, QDT.IsMinor As MinorType, " & _
                "   " & _
                "   CONVERT(varchar(10), ISNULL(QRD.SampleRqstCriticalRowID,'')) As SampleRqstCriticalRowID, CONVERT(varchar(10), ISNULL(QDT.pRowID,'')) As POItemHdrCriticalRowID, " & _
                "   CONVERT(varchar(MAX), '') As DefectMessage, 0 As recDirty, 0 As RemoveFlag" & _
              " FROM POItemHdrCritical QDT " & _
              " " & IIf(intMode > 0, "LEFT", "INNER") & " JOIN QRAuditBatchDetails QRD On QRD.QRPOItemDtlRowID = '" & strPOItemID & "' " & _
              " 	        And QRD.POItemHdrCriticalRowID = QDT.pRowID AND ISNULL(QRD.DefectID,'') = '' " & _
              " WHERE QDT.POItemHdrID = '" & Trim(dtHdr.Rows(0).Item("POHdrRowID")) & "'"
            strQry &= " AND ISNULL(QDT.ActivityID,'') = '" & Trim(dtHdr.Rows(0).Item("ActivityID")) & "' "
            '------------------------------------------------------------------
            strQry &= " Order by DCLTypeSeq, DCLTypeDs, DefectName, DefectCode, pRowID "
            ' ============================================================================================

            '----- Load Audit Log ---------------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select Top 1 DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRWork.recAddDt) As recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRWork.recDt) As recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName " & _
                " From QRAuditBatchDetails QRWork " & _
                " Left Join UserMaster um On um.pUserID = QRWork.recUser " & _
                " Left Join UserMaster Addum On Addum.pUserID = QRWork.recAddUser " & _
                " Where QRWork.QRPOItemDtlRowID = '" & strPOItemID & "' "
            '------------------------------------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select CriticalDefect As Critical, MajorDefect As Major, MinorDefect As Minor, " & _
                " (CriticalDefect+MajorDefect+MinorDefect) as Total " & _
                " From QRPOItemDtl " & _
                " Where pRowID = '" & strPOItemID & "' "
            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtDefects = DataSet.Tables(0)
            dtDefectCount = DataSet.Tables(2)
            '------------------------------------------------------------------

            '----- Audit Log --------------------------------------------------
            If DataSet.Tables(1).Rows.Count > 0 Then
                strAuditLog = "Created on " & Format(DataSet.Tables(1).Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If DataSet.Tables(1).Rows(0).Item("recAddDt") < DataSet.Tables(1).Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(DataSet.Tables(1).Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(DataSet.Tables(1).Rows(0).Item("recUserName"))
            End If
            '------------------------------------------------------------------
        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayQRItemHeader()
            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='GroupHead' height='22'>")
            Response.Write("<td nowrap align='left' colspan='5'><a id='Top' class='GroupHead'>")
            Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection No. " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & "</a>&nbsp;</td>")
            Response.Write("<td noWrap align='right'>")
            Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:CloseME()' />&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- Vendor, Vendor Address, & inspection level----------------------->
            Response.Write("<tr style='height:20px'>")
            Response.Write("<td width='2%' class='BorderRight BorderBottom questext2' width='2%' valign='middle' nowrap>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30, "Company", "Vendor") & "&nbsp;</td>")
            Response.Write("<td  width='28%'class='BorderRight BorderBottom questext2'>")
            If Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30 Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Vendor") & "</a>&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("<td width='2%' class='BorderRight BorderBottom questext2' width='2%' rowspan='3' valign='top' nowrap>&nbsp;Location&nbsp;</td>")
            Response.Write("<td  width='38%' rowspan='3' valign='top' class='BorderRight BorderBottom questext2'>")
            If Trim(dtHdr.Rows(0).Item("VenCorpAddress")) = "" Then
                Response.Write("Off-site")
            Else
                Response.Write(Replace(Replace(dtHdr.Rows(0).Item("VenCorpAddress"), Chr(10), ""), Chr(13), "<br />"))
            End If
            Response.Write("</td>")
            Response.Write("<td nowrap width='12%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;Inspection Level&nbsp;</td>")
            Response.Write("<td width='18%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "IL" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("InspectionLevelId") & Chr(34) & ")' class='questions'>" & dtHdr.Rows(0).Item("InspectionLvlDescr") & "</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- Customer, _____________, & Quality Defect(Minor) ----------------------->
            Response.Write("<tr style='height:20px'>")
            Response.Write("<td width='2%' class='BorderRight BorderBottom questext2' width='2%' valign='middle' nowrap>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "Company", "Customer") & "&nbsp;</td>")
            Response.Write("<td  width='28%'class='BorderRight BorderBottom questext2'>")
            If Val(dtHdr.Rows(0).Item("POType")) > 50 Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("CompanyName") & "</a>")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Customer") & "</a>")
            End If
            Response.Write("</td>")

            Response.Write("<td width='12%' class='BorderRight BorderBottom questext2' width='2%' valign='middle' nowrap>&nbsp;Quality Level <sup>Major</sup>&nbsp;</td>")
            Response.Write("<td  width='18%'class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "QL" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("QLMajorId") & Chr(34) & ")' class='questions'>" & dtHdr.Rows(0).Item("QualityMajorDescr") & "</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- QR/Inspector, ____________, &  Quality Level(Minor) ----------------------->
            Response.Write("<tr style='height:20px'>")
            Response.Write("<td width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;Inspector&nbsp;</td>")
            Response.Write("<td width='18%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "QR" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("QRID") & Chr(34) & ")' class='AncHomePage'>")
            Response.Write(dtHdr.Rows(0).Item("QR"))
            If Trim(dtHdr.Rows(0).Item("QR")) <> Trim(dtHdr.Rows(0).Item("InspectorName")) Then
                Response.Write("&nbsp;/&nbsp;" & dtHdr.Rows(0).Item("InspectorName"))
            End If
            Response.Write("&nbsp;</a>")
            Response.Write("</td>")
            Response.Write("<td width='12%' class='BorderRight BorderBottom questext2' width='2%' valign='middle'>&nbsp;Quality Level <sup>Minor</sup>&nbsp;</td>")
            Response.Write("<td width='18%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "QL" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("QLMinorId") & Chr(34) & ")' class='questions'>" & dtHdr.Rows(0).Item("QualityMinorDescr") & "</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- PO No, Ex Factory, & Available Qty ----------------------->
            Response.Write("<tr style='height:20px'>")
            Response.Write("<td width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;PO&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='AncHomePage'>")
            Response.Write(Trim(dtHdr.Rows(0).Item("PONO")) & IIf(Trim(dtHdr.Rows(0).Item("PONO")) = "", "", "&nbsp;/&nbsp;") & Trim(dtHdr.Rows(0).Item("IIPONO")))
            Response.Write("</a>")
            If dtHdr.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtHdr.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf(dtHdr.Rows(0).Item("POStatus") > 0, " /", "") & "</sup></span>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtHdr.Rows(0).Item("POStatus") = 65, "Closed", IIf(dtHdr.Rows(0).Item("POStatus") = 50, "Cancel", IIf(dtHdr.Rows(0).Item("POStatus") = 20, "On Hold", ""))) & "</sup></span>")

            Dim strValueCaption, strValueDate As String
            If Not IsDBNull(dtHdr.Rows(0).Item("EstimatedDt")) Then
                strValueCaption = "Target Date" : strValueDate = Format(dtHdr.Rows(0).Item("EstimatedDt"), "dd-MMM-yyyy")
            ElseIf Not IsDBNull(dtHdr.Rows(0).Item("ExFactory")) Then
                strValueCaption = "Ex-Factory" : strValueDate = Format(dtHdr.Rows(0).Item("ExFactory"), "dd-MMM-yyyy")
            ElseIf Not IsDBNull(dtHdr.Rows(0).Item("ConfirmDelDt")) Then
                strValueCaption = "Conf. Date" : strValueDate = Format(dtHdr.Rows(0).Item("ConfirmDelDt"), "dd-MMM-yyyy")
            ElseIf Not IsDBNull(dtHdr.Rows(0).Item("DeliveryDt")) Then
                strValueCaption = "Delivery Date" : strValueDate = Format(dtHdr.Rows(0).Item("DeliveryDt"), "dd-MMM-yyyy")
            ElseIf Not IsDBNull(dtHdr.Rows(0).Item("BuyerPODt")) Then
                strValueCaption = IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "PO Ref. Date", "Buyer PO Date") : strValueDate = Format(dtHdr.Rows(0).Item("BuyerPODt"), "dd-MMM-yyyy")
            Else
                strValueCaption = IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "Issue Date", "Receipt Date") : strValueDate = Format(dtHdr.Rows(0).Item("ReciptDate"), "dd-MMM-yyyy")
            End If
            Response.Write("</td>")
            Response.Write("<td width='2%' nowrap class='BorderRight BorderBottom questext2'>&nbsp;" & strValueCaption & "&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("PODtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "302016000", "301016000") & Chr(34) & ")' class='AncHomePage'>" & strValueDate & "</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='12%' class='BorderRight BorderBottom questext2' width='2%' valign='middle'>&nbsp;Available Quantity&nbsp;</td>")

            Response.Write("<td width='18%' class='BorderRight BorderBottom questext2'>" & Format(intAvailableQty, "##0") & "</td>")
            Response.Write("</tr>")

            ' ------- Item  --------->
            Response.Write("<tr style='height:20px'>")
            Response.Write("<td width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;Style No.&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions'>")
            Response.Write(FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")) & IIf(Trim(dtHdr.Rows(0).Item("Product")) = "", "", " (" & Trim(dtHdr.Rows(0).Item("Product")) & ")"))
            If Trim(dtHdr.Rows(0).Item("ColorDescrDtl")) <> "" Then Response.Write(" (" & Trim(dtHdr.Rows(0).Item("ColorDescrDtl")) & ")")
            Response.Write("</a>")
            If Trim(dtHdr.Rows(0).Item("SampleRqstHdrlRowID")) <> "" Then
                Response.Write("&nbsp;<IMG style='CURSOR: hand' alt='Sampling' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_preview.gif' onclick='javascript:CallForm(" & Chr(34) & "SRE" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("SampleRqstHdrlRowID")) & Chr(34) & ")'>")
            End If
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("POID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questext2'>" & IIf(InStr("__71__76__", "_" & Format(Val(dtHdr.Rows(0).Item("POType")), "00") & "_") > 0, "Vendor Ref.", "Customer Ref.") & "</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td " & IIf(InStr("__21__26__71__76__", "_" & Format(Val(dtHdr.Rows(0).Item("POType")), "00") & "_") < 1, "width='28%'", "width='58%' colspan='3'") & " class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("POID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='AncHomePage'>")
            Response.Write(IIf(InStr("__71__76__", "_" & Format(Val(dtHdr.Rows(0).Item("POType")), "00") & "_") > 0, Trim(dtHdr.Rows(0).Item("VendorItemRef")), Trim(dtHdr.Rows(0).Item("CustomerItemRef"))) & "&nbsp;")
            Response.Write("</a>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtHdr.Rows(0).Item("POItemStatus") = 65, "Closed", IIf(dtHdr.Rows(0).Item("POItemStatus") = 50, "Cancel", IIf(dtHdr.Rows(0).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup></span>")
            Response.Write("</td>")
            If InStr("__21__26__71__76__", "_" & Format(Val(dtHdr.Rows(0).Item("POType")), "00") & "_") < 1 Then
                Response.Write("<td nowrap width='12%' class='BorderRight BorderBottom questext2' valign='middle'>")
                Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("POID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questext2'>Vendor Ref.</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("<td width='18%' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("POID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='AncHomePage'>")
                Response.Write(Trim(dtHdr.Rows(0).Item("VendorItemRef")) & "&nbsp;")
                Response.Write("</a>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            ' ------- Date, Activity, Status & Defective Piece Number --------->
            Response.Write("<tr style='height:20px'>")
            Response.Write("<td colspan='6' nowrap align='left' class='BorderLeft BorderRight BorderBottomSilver questext2' valign='middle'>")
            Response.Write("&nbsp;<span class='Bold'>" & dtHdr.Rows(0).Item("Activity") & "</span>")
            Response.Write("&nbsp;Inspection No. <span class='Bold'>" & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & "</span>")
            Response.Write("&nbsp;on&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("inspectionDt")) & "</span>")
            Response.Write("&nbsp;<span class='ErrorMessage'><sup>" & dtHdr.Rows(0).Item("StatusDescr") & "</sup></span>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

        End Sub
        Public Sub DisplayDefectList()
            Dim strValue As String

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_InspectionEntryDefectPoints_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "img_InspectionEntryDefectPoints_SelectHelpIcon" & Chr(34) & ", ##SHOW##)"

            '================= Product Table =======================================================
            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24' onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td nowrap width='100%' colspan='6' align='left' valign='middle' class='BorderLeftSilver BorderRightSilver BorderTopSilver questions Bold SmallCaps'>")
            Response.Write("&nbsp;Quality Check-list &amp; Defects")
            If dtDefects.Rows.Count > 0 Then Response.Write(" [" & Format(dtDefects.Rows.Count, "##,##0") & "]")

            Response.Write("<input type='button' name='btnInspectionEntryDefectPoints_AddRow' id='btnInspectionEntryDefectPoints_AddRow' onclick='InspectionEntryDefectPoints_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdInspectionEntryDefectPoints_AddRowDs' id='hdInspectionEntryDefectPoints_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdInspectionEntryDefectPoints_AddRowID' id='hdInspectionEntryDefectPoints_AddRowID' />")
            Response.Write("<input type='hidden' name='hdInspectionEntryDefectPoints_Save' id='hdInspectionEntryDefectPoints_Save' />")

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver'>")
            Response.Write("<table id='InspectionEntryDefectPoints_Table' name='InspectionEntryDefectPoints_Table' width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End Product Table =======================================================
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetDefectMasterDetails(ByVal strDefectCode As String, ByVal strPOItemID As String, ByVal strActivityID As String, ByVal strCatID As String, ByVal strSubCatgID As String, ByVal strProdID As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strRtnVal, strQuery As String
            Dim ds As DataSet

            ' ------- Set Return Value ------------------------------
            ' Defect ID, Defect Code, Defect Name, Defect Message, IsCritical, IsMajor, IsMonor
            strRtnVal = IIf(intCodeType > 0, "", strDefectCode) _
                & "|" & IIf(intCodeType > 0, strDefectCode, "") _
                & "||##ERROR##|0|0|0|||"
            ' -------------------------------------------------------

            ' ------- Check Blank Code ------------------------------
            If Trim(strDefectCode) = "" Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", "Please specify either Code or Description")
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Initialize Variables --------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            ' -------------------------------------------------------

            '' ------- Load PO Item Product Details ------------------
            'strQuery = "Select ItemMst.ProdID, gdProd.chrVal3 As ProdSubCatgID, gdSCatg.chrVal1 ProdCatgID " & _
            '    " From QRPOItemDtl QRPOItem " & _
            '    " Inner join POItemDtl PODtl on PODtl.pRowID=QRPoitem.PoItemDtlRowID " & _
            '    " Inner Join ItemMst on ItemMst.pRowID = PODtl.ItemID " & _
            '    " Inner Join GenMst gdProd on gdProd.pGenRowID = ItemMst.ProdID " & _
            '    " Inner Join GenMst gdSCatg on gdSCatg.pGenRowID = gdProd.chrVal3 " & _
            '    " Where QRPOItem.pRowID='" & Trim(strPOItemID) & "' "
            'ds = CommonFxn.GetData(strQuery)
            'If ds.Tables(0).Rows.Count < 1 Then
            '    strRtnVal = Replace(strRtnVal, "##ERROR##", "Unable to load Product Details")
            '    Return strRtnVal
            'End If
            'strCatID = ds.Tables(0).Rows(0).Item("ProdCatgID")
            'strSubCatgID = ds.Tables(0).Rows(0).Item("ProdSubCatgID")
            'strProdID = ds.Tables(0).Rows(0).Item("ProdID")
            '' -------------------------------------------------------

            ' ------- Load Defect Point Details ---------------------
            strQuery = " Select dm.pRowID, dm.Code, dm.DefectName, dm.InspectionStage, dm.chkCritical, dm.chkMajor, dm.chkMinor, DM.recEnable, " & _
                "     ISNULL(DM.DCLTypeID,'') As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, " & _
                " ( Select Count(*) From DefectApplicableMatrix DAM " & _
                "           Where(DAM.DefectID = DM.pRowID And DAM.recEnable = 1) " & _
                "		And DAM.CategoryID = '" & Trim(strCatID) & "'  " & _
                "		And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" & Trim(strSubCatgID) & "')  " & _
                "		And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" & Trim(strProdID) & "')  " & _
                " ) As ProdCount " & _
                " From DefectMaster DM " & _
                " LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = DM.DCLTypeID " & _
                " Where 1=1 "
            If intCodeType > 0 Then
                strQuery &= " And dm.Code = '" & Trim(strDefectCode) & "' "
            Else
                strQuery &= " And dm.pRowID = '" & Trim(strDefectCode) & "' "
            End If
            ds = CommonFxn.GetData(strQuery)
            ' -------------------------------------------------------

            ' ------- Invalid Defect Code ---------------------------
            If ds.Tables(0).Rows.Count < 1 Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", "Defect Code not found")
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Build String ----------------------------------
            strRtnVal = "" & Trim(ds.Tables(0).Rows(0).Item("pRowID")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("Code"), "'", "&#39;")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("DefectName"), "'", "&#39;")) _
                & "|" & "##ERROR##" _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkCritical"), "0") _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkMajor"), "0") _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkMinor"), "0") _
                & "|" & Trim(ds.Tables(0).Rows(0).Item("DCLTypeID")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("DCLTypeDs"), "'", "&#39;")) _
                & "|" & ""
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

            ' ------- Defect Code not Applicable --------------------
            strQuery = Trim(ds.Tables(0).Rows(0).Item("InspectionStage"))
            If Val(strQuery) > 0 Then
                strQuery = Mid(strQuery, Val(Mid(strActivityID, 5, 6)), 1)
                If Val(strQuery) < 1 Then
                    strRtnVal = Replace(strRtnVal, "##ERROR##", "Defect is not applicable for the Inspection Stage")
                    Return strRtnVal
                End If
            End If
            ' -------------------------------------------------------

            strRtnVal = Replace(strRtnVal, "##ERROR##", "")
            Return strRtnVal
        End Function
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim blnDtlDirty As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            ' -- Get Form Values ---------------------------------------------------
            blnDtlDirty = GetDefectDtl()
            ' ----------------------------------------------------------------------

            If Not blnDtlDirty Then Exit Sub

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            For i = 0 To dtDefects.Rows.Count - 1
                If Trim(dtDefects.Rows(i).Item("pRowID")) = "" Then     ' Insert 
                    If Trim(dtDefects.Rows(i).Item("DefectName")) <> "" And dtDefects.Rows(i).Item("RemoveFlag") < 1 _
                            And (blnCheckList Or Trim(dtDefects.Rows(i).Item("DefectComments")) <> "" _
                                    Or (Val(dtDefects.Rows(i).Item("CriticalDefect")) + Val(dtDefects.Rows(i).Item("MajorDefect")) + Val(dtDefects.Rows(i).Item("MinorDefect"))) > 0) Then
                        strNewRowID = CommonFxn.GenerateNewID("QRAuditBatchDetails")
                        strQry = " Insert Into QRAuditBatchDetails ( pRowID, LocID, QRPOItemDtlRowID, " & _
                            "   DefectID, DefectName, DCLTypeID, DefectComments, " & _
                            "   CriticalDefect, MajorDefect, MinorDefect, CriticalType, MajorType, MinorType, " & _
                            "   SampleRqstCriticalRowID, POItemHdrCriticalRowID, recAddDt, recDt, recAddUser, recUser) " & _
                            " Values( '" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strPOItemID) & "', " & _
                            " " & IIf(Trim(dtDefects.Rows(i).Item("DefectID")) = "", "null", "'" & Trim(dtDefects.Rows(i).Item("DefectID")) & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(i).Item("DefectID")) <> "", "null", "'" & Replace(Trim(dtDefects.Rows(i).Item("DefectName")), "'", "''") & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(i).Item("DefectID")) <> "" Or Trim(dtDefects.Rows(i).Item("DCLTypeID")) = "", "null", "'" & Trim(dtDefects.Rows(i).Item("DCLTypeID")) & "'") & ", " & _
                            " '" & Replace(Trim(dtDefects.Rows(i).Item("DefectComments")), "'", "''") & "', " & _
                            " " & Val(Trim(dtDefects.Rows(i).Item("CriticalDefect"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(i).Item("MajorDefect"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(i).Item("MinorDefect"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(i).Item("CriticalType"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(i).Item("MajorType"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(i).Item("MinorType"))) & "," & _
                            " " & IIf(Trim(dtDefects.Rows(i).Item("SampleRqstCriticalRowID")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(i).Item("SampleRqstCriticalRowID")), "'", "''") & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(i).Item("POItemHdrCriticalRowID")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(i).Item("POItemHdrCriticalRowID")), "'", "''") & "'") & ", " & _
                            " getdate(), getdate(),'" & Trim(CommonFxn.User.ID) & "','" & Trim(CommonFxn.User.ID) & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not save Audit Defects Details for Defect: " & Trim(dtDefects.Rows(i).Item("DefectCode")))
                            Exit Sub
                        End If
                    End If
                Else
                    If Trim(dtDefects.Rows(i).Item("DefectName")) <> "" And dtDefects.Rows(i).Item("RemoveFlag") < 1 _
                            And (blnCheckList Or Trim(dtDefects.Rows(i).Item("DefectComments")) <> "" _
                                    Or (Val(dtDefects.Rows(i).Item("CriticalDefect")) + Val(dtDefects.Rows(i).Item("MajorDefect")) + Val(dtDefects.Rows(i).Item("MinorDefect"))) > 0) Then
                        strQry = " Update QRAuditBatchDetails set " & _
                            " DefectID = " & IIf(Trim(dtDefects.Rows(i).Item("DefectID")) = "", "null", "'" & Trim(dtDefects.Rows(i).Item("DefectID")) & "'") & ", " & _
                            " DefectName = " & IIf(Trim(dtDefects.Rows(i).Item("DefectID")) <> "", "null", "'" & Replace(Trim(dtDefects.Rows(i).Item("DefectName")), "'", "''") & "'") & ", " & _
                            " DCLTypeID = " & IIf(Trim(dtDefects.Rows(i).Item("DefectID")) <> "" Or Trim(dtDefects.Rows(i).Item("DCLTypeID")) = "", "null", "'" & Trim(dtDefects.Rows(i).Item("DCLTypeID")) & "'") & ", " & _
                            " DefectComments = '" & Replace(Trim(dtDefects.Rows(i).Item("DefectComments")), "'", "''") & "', " & _
                            " CriticalDefect = " & Val(Trim(dtDefects.Rows(i).Item("CriticalDefect"))) & "," & _
                            " MajorDefect = " & Val(Trim(dtDefects.Rows(i).Item("MajorDefect"))) & "," & _
                            " MinorDefect = " & Val(Trim(dtDefects.Rows(i).Item("MinorDefect"))) & "," & _
                            " CriticalType = " & Val(Trim(dtDefects.Rows(i).Item("CriticalType"))) & "," & _
                            " MajorType = " & Val(Trim(dtDefects.Rows(i).Item("MajorType"))) & "," & _
                            " MinorType = " & Val(Trim(dtDefects.Rows(i).Item("MinorType"))) & "," & _
                            " recDt = getdate(), recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                            " Where QRPOItemDtlRowID = '" & Trim(strPOItemID) & "' " & _
                            "       And pRowID = '" & Trim(dtDefects.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not save Audit Defects Details for Defect: " & Trim(dtDefects.Rows(i).Item("DefectCode")))
                            Exit Sub
                        End If
                    Else
                        strQry = " Delete QRAuditBatchDetails " & _
                            " Where QRPOItemDtlRowID = '" & Trim(strPOItemID) & "' " & _
                            "       And pRowID = '" & Trim(dtDefects.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not remove Audit Defects Details for Defect: " & Trim(dtDefects.Rows(i).Item("DefectCode")))
                            Exit Sub
                        End If
                    End If
                End If
            Next

            If Not UpdateDefectCount(strPOItemID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            '' --------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            intSaveSuccess = 1
        End Sub
        Private Function UpdateDefectCount(ByVal strQRPOItemID As String) As Boolean

            strQry = "Update QRPOItemDtl set CriticalDefect = " & dtDefectCount.Rows(0).Item("Critical") & ", " & _
                " MajorDefect = " & dtDefectCount.Rows(0).Item("Major") & ", " & _
                " MinorDefect = " & dtDefectCount.Rows(0).Item("Minor") & ", " & _
                " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(strQRPOItemID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False


            strQry = "Select CriticalDefect = ISNULL(Sum(CriticalDefect),0), " & _
                " MajorDefect = ISNULL(Sum(MajorDefect),0), " & _
                " MinorDefect = ISNULL(Sum(MinorDefect),0) " & _
                " From QRPOItemDtl " & _
                " Where QRPOItemDtl.QRHdrID = '" & Trim(strInspectionID) & "'"
            DataSet = CommonFxn.GetData(strQry)


            strQry = "Update QRFeedbackHdr set " & _
                " CriticalDefect = " & DataSet.Tables(0).Rows(0).Item("CriticalDefect") & ", " & _
                " MajorDefect = " & DataSet.Tables(0).Rows(0).Item("MajorDefect") & ", " & _
                " MinorDefect = " & DataSet.Tables(0).Rows(0).Item("MinorDefect") & ", " & _
                " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(strInspectionID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            Return True
        End Function
        Private Function GetDefectDtl() As Boolean
            Dim strTemp, strVal, sDefectID, sSmplRqstCriticalID, sPOItemHdrCriticalID, arrTemp(), arr() As String
            Dim i, intDefect0, intDefect1, intDefect2 As Integer
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            blnDirty = False
            strTemp = Request("hdInspectionEntryDefectPoints_Save")

            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            intDefect0 = 0 : intDefect1 = 0 : intDefect2 = 0
            For i = 0 To arrTemp.Length - 1
                arr = Split(arrTemp(i), "!~|")
                If arr.Length < 16 Then ReDim Preserve arr(15)
                intDefect0 += Val(arr(8)) : intDefect1 += Val(arr(9)) : intDefect2 += Val(arr(10))

                ' -- Set DefectID & SampleRqstCriticalID--------------------------------
                strVal = Trim(arr(0)) : sDefectID = "" : sSmplRqstCriticalID = "" : sPOItemHdrCriticalID = ""
                If strVal.StartsWith("#") Then
                    sSmplRqstCriticalID = Trim(Replace(strVal, "#", "")) : strVal = "SampleRqstCriticalRowID = '" & Trim(sSmplRqstCriticalID) & "'"
                ElseIf strVal.StartsWith("~") Then
                    sPOItemHdrCriticalID = Trim(Replace(strVal, "~", "")) : strVal = "POItemHdrCriticalRowID = '" & Trim(sPOItemHdrCriticalID) & "' "
                ElseIf LCase(strVal) = "null" Then
                    strVal = "pRowID = '" & Trim(arr(1)) & "' "
                Else : sDefectID = strVal : strVal = "DefectID = '" & Trim(sDefectID) & "' "
                End If
                dr = dtDefects.Select(strVal)
                ' ----------------------------------------------------------------------

                ' -- Set Value to Data Table--------------------------------------------
                If dr.Length < 1 Then
                    Ndr = dtDefects.NewRow
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("DefectID") = sDefectID
                    Ndr.Item("DefectCode") = Trim(arr(2))
                    Ndr.Item("DefectName") = Trim(arr(3))
                    Ndr.Item("DefectMessage") = Trim(arr(4))
                    Ndr.Item("CriticalType") = Val(arr(5))
                    Ndr.Item("MajorType") = Val(arr(6))
                    Ndr.Item("MinorType") = Val(arr(7))
                    Ndr.Item("CriticalDefect") = Val(arr(8))
                    Ndr.Item("MajorDefect") = Val(arr(9))
                    Ndr.Item("MinorDefect") = Val(arr(10))
                    Ndr.Item("TotalDefects") = Val(arr(11))
                    Ndr.Item("DCLTypeID") = Trim(arr(12))
                    Ndr.Item("DCLTypeDs") = Trim(arr(13))
                    Ndr.Item("DefectComments") = Trim(arr(14))
                    Ndr.Item("SampleRqstCriticalRowID") = sSmplRqstCriticalID
                    Ndr.Item("POItemHdrCriticalRowID") = sPOItemHdrCriticalID
                    Ndr.Item("RemoveFlag") = Val(arr(15))
                    Ndr.Item("recDirty") = 1
                    dtDefects.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    If dr(0).Item("DefectID") <> sDefectID _
                            Or dr(0).Item("DefectCode") <> Trim(arr(2)) _
                            Or dr(0).Item("DefectName") <> Trim(arr(3)) _
                            Or dr(0).Item("DefectMessage") <> Trim(arr(4)) _
                            Or dr(0).Item("CriticalType") <> Val(arr(5)) _
                            Or dr(0).Item("MajorType") <> Val(arr(6)) _
                            Or dr(0).Item("MinorType") <> Val(arr(7)) _
                            Or dr(0).Item("CriticalDefect") <> Val(arr(8)) _
                            Or dr(0).Item("MajorDefect") <> Val(arr(9)) _
                            Or dr(0).Item("MinorDefect") <> Val(arr(10)) _
                            Or dr(0).Item("TotalDefects") <> Val(arr(11)) _
                            Or dr(0).Item("DCLTypeID") <> Trim(arr(12)) _
                            Or dr(0).Item("DCLTypeDs") <> Trim(arr(13)) _
                            Or dr(0).Item("DefectComments") <> Trim(arr(14)) _
                            Or dr(0).Item("RemoveFlag") <> Val(arr(15)) Then

                        dr(0).Item("DefectCode") = Trim(arr(2))
                        dr(0).Item("DefectName") = Trim(arr(3))
                        dr(0).Item("DefectMessage") = Trim(arr(4))
                        dr(0).Item("CriticalType") = Val(arr(5))
                        dr(0).Item("MajorType") = Val(arr(6))
                        dr(0).Item("MinorType") = Val(arr(7))
                        dr(0).Item("CriticalDefect") = Val(arr(8))
                        dr(0).Item("MajorDefect") = Val(arr(9))
                        dr(0).Item("MinorDefect") = Val(arr(10))
                        dr(0).Item("TotalDefects") = Val(arr(11))
                        dr(0).Item("DCLTypeID") = Trim(arr(12))
                        dr(0).Item("DCLTypeDs") = Trim(arr(13))
                        dr(0).Item("DefectComments") = Trim(arr(14))
                        dr(0).Item("RemoveFlag") = Val(arr(15))
                        dr(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            ' ----------------------------------------------------------------------

            ' -- Get Critical, Major, Minor & Total Count---------------------------
            dtDefectCount.Rows(0).Item("Critical") = intDefect0
            dtDefectCount.Rows(0).Item("Major") = intDefect1
            dtDefectCount.Rows(0).Item("Minor") = intDefect2
            dtDefectCount.Rows(0).Item("Total") = intDefect0 + intDefect1 + intDefect2
            ' ----------------------------------------------------------------------
            Return blnDirty
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_InspectionEntry_DefectPoints() As String

            Dim iLoop As Integer
            Dim strSomeScript, sDefectCount, sIsDefect As String

            strSomeScript = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "InspectionEntryDefectPoints_setVars(" & intMode & ", " _
                & " " & intDefectListType & ", " & IIf((blnCheckList OrElse intDefectListType = 2), "1", "0") & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ProdCatgID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ProdSubCatgID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ProdID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(strPOItemID) & Chr(34) & ", " _
                & " " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtDefects.Rows.Count - 1
                sDefectCount = Val(dtDefects.Rows(iLoop).Item("CriticalDefect")) & "|" & Val(dtDefects.Rows(iLoop).Item("MajorDefect")) & "|" & Val(dtDefects.Rows(iLoop).Item("MinorDefect"))
                sIsDefect = Val(dtDefects.Rows(iLoop).Item("CriticalType")) & "|" & Val(dtDefects.Rows(iLoop).Item("MajorType")) & "|" & Val(dtDefects.Rows(iLoop).Item("MinorType"))

                strSomeScript &= "InspectionEntryDefectPoints_addItem(" _
                    & " '" & Trim(dtDefects.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Trim(dtDefects.Rows(iLoop).Item("DefectID")) & "', " _
                    & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectCode")), "'", "&#39;") & "', " _
                    & " '" & Replace(Replace(Trim(dtDefects.Rows(iLoop).Item("DefectName")), "'", "&#39;"), vbCrLf, " ") & "', " _
                    & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectMessage")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtDefects.Rows(iLoop).Item("DCLTypeID")) & "', " _
                    & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DCLTypeDs")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectComments")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtDefects.Rows(iLoop).Item("SampleRqstCriticalRowID")) & "', " _
                    & " '" & Trim(dtDefects.Rows(iLoop).Item("POItemHdrCriticalRowID")) & "', " _
                    & " " & Val(dtDefects.Rows(iLoop).Item("RemoveFlag")) & ", " _
                    & " '" & sDefectCount & "', '" & sIsDefect & "', " _
                    & " '" & Val(dtDefects.Rows(iLoop).Item("TotalDefects")) & "');" & vbNewLine
            Next
            If dtDefects.Rows.Count < 1 Then strSomeScript &= "InspectionEntryDefectPoints_AddNewRow();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionEntryDefectPoints_SetIndex(InspectionEntryDefectPoints_Heading_Rows);" & vbNewLine
            ' '' ---------------------------------------------------------------------------------------------

            '' ---------- Calculate Totals -----------------------------------------------------------------
            strSomeScript &= "InspectionEntryDefectPoints_CalcDefectCountAll();" & vbNewLine
            ' '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InspectionEntryDefectPoints,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('INSPECTIONENTRYDEFECTPOINTS', InspectionEntryDefectPoints, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ----- Load Combo Arrays -----------------------------------------------
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("500", "", "", "", ""), "InspectionEntryDefectPoints_DCLType", , "[General]"))
            ' -----------------------------------------------------------------------

            '' ---- On Demand -------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("InspectionEntryDefectPoints_JS", "Scripts/InspectionEntryDefectPoints.js")
            sbScript.Append(BuildClientSideScript_InspectionEntry_DefectPoints())
            '' ----------------------------------------------------------------------

            '' ---- Call Form -------------------------------------------------------
            sbScript.Append("function CallForm(jGenID,jRowID, jType, jType2) {" & vbNewLine)
            sbScript.Append("	switch (jGenID) {" & vbNewLine)
            sbScript.Append("		case 'CUS' :     // Customer" & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID='+jRowID+'&Mode=1&Param=1|');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("		case 'VEN' :     // Vendor" & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID='+jRowID+'&Mode=1&Param=1|');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("		case 'COENTRY' :     // Company" & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=90&OptionId=301087000&AssociateTypeID=91&AssoType=91&AssoID='+jRowID+'&Mode=1&Param=1|');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'SET':         // SET " & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/Master/ItemMaster/StyleEntry.aspx?OptionId=301061000&pRowID=' + jRowID + '&Mode=1&Param=');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'SMPL':        // SPLIT " & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/Sampling/SmplNav.aspx?OptionID=301006000&mode=&RefID=&DtlID=&ItemID=' + jRowID + '');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'SRE':         // Sample Request Entry " & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/Sampling/SmplEntry.aspx?OptionId=301006000&Mode=&pRowID='+jRowID+'&Param=');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'QR' :     // QR " & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/Master/Team/SubTeamEntry.aspx?OptionId=" & strOptionID & "&TeamType=03&pRowID=' + jRowID + '&Mode=2&Param=');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'DEFMAST' :  //Quality Level " & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/QRInspection/QualityDefTypeNav.aspx?OptionID=301067000&param=&OpenMode=0');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'QL' :  //Quality Level " & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/QRInspection/QualityLevel.aspx?OptionID=" & strOptionID & "&intmode=2&pRowID='+jRowID+'');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'IL' : //Inspection Level " & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/QRInspection/InspectionLevel.aspx?OptionID=<" & strOptionID & "&intmode=2&pRowID='+jRowID+'');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'BPO':   //PO " & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/PO/poentry.aspx?OptionId='+jType+'&Mode=&pRowID='+jRowID+'&Param=');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'POI': " & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/PO/POItemEntry.aspx?OptionID='+jType2+'&mode=&POID='+jRowID+'&DtlID='+jType+'&ItemID=');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("        case 'CAL':" & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/TnA/TnACalendar.aspx?OptionID='+jType+'&POItemRowID='+jRowID+'');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("		default :" & vbNewLine)
            sbScript.Append("            	window.open(jRootPath+'/Master/General/GenRight.aspxGenID='+jGenID+'&MainID='+jRowID+'&pRowID=&GenTypeID=05&OptionID=301085000');" & vbNewLine)
            sbScript.Append("            	break;" & vbNewLine)
            sbScript.Append("			} // switch" & vbNewLine)
            sbScript.Append("	return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("   var oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("   if(oForm != null) {" & vbNewLine)
                sbScript.Append("       SetParentValueByID('hdRefresh','',1);" & vbNewLine)
                sbScript.Append("       oForm.submit();" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
                sbScript.Append("   CloseME();" & vbNewLine)
            End If

            If intRefresh = 1 Then
                sbScript.Append("   var oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("   if(oForm != null) {" & vbNewLine)
                sbScript.Append("       SetParentValueByID('hdRefresh','',1);" & vbNewLine)
                sbScript.Append("       var oObj = GetParentObjectByID('btnSubmit');" & vbNewLine)
                sbScript.Append("       if(oObj != null) oObj.click();" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
                sbScript.Append("   CloseME();" & vbNewLine)
            End If

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(800, screen.availHeight - 100, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
