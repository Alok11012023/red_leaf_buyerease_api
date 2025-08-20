Partial Public Class ReportFxn

#Region " 120 - Generate - QR Listing "
    Public Function QRInspectionListing120() As DataTable
        Dim strSql, strValue, strValue1, strSelectedActivityList As String
        Dim intColLoop, intRowLoop As Integer
        Dim dtRep As DataTable

        strValue = ""
        strReportName = "Inspection Report Listing"
        blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
        IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

        ' == Build Activity Columns ====================================================================
        strSelectedActivityList = GetSelectedActivityList("100")
        strSql = "Select pGenRowID From GenMst " & _
            " Where GenID = '555' And recEnable = 1 "
        If Trim(strSelectedActivityList) <> "" Then
            strSql &= " And pGenRowID in (" & Trim(strSelectedActivityList) & ")"
        Else : strSql &= " And 1=2 "
        End If
        strSql &= " Order by pGenRowID "
        ds = CommonFxn.GetData(strSql)

        strValue = ""
        For intColLoop = 0 To ds.Tables(0).Rows.Count - 1
            strValue &= " Convert(varchar(100),'') As QRParam_IsApplicable_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(100),'') As QRParam_OptionSelected_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(max), null) As QRParam_Remarks_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", "
        Next
        ' ==============================================================================================

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                "                   Where ( (c1.ContextType = '71' And c1.ContextID = QRHdr.pRowID) ) " & _
                "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
                "       )) " & _
                " + ' of ' + " & _
                " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                "                   Where ( (c1.ContextType = '71' And c1.ContextID = QRHdr.pRowID) ) " & _
                "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If

        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
                "                           Where (e1.ContextType = '71' And e1.ContextID = QRHdr.pRowID) " & _
                "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If
        ' ==============================================================================================

        strQry = " Select QRHdr.pRowID as _H_pRowID, QRPOItemHdr.pRowID AS _H_QRPOItemHdrID, " & _
            " QRHdr.pRowID As Inspection_No, QRHdr.InspectionDt as Inspection_Date, " & _
            " QRHdr.recApproveDt As Approved_on, " & _
            " ISNULL(QRHdr.ArrivalTime, '') as Arrival_Time, ISNULL(QRHdr.InspStartTime,'') As Inspection_Start_Time, " & _
            " ISNULL(QRHdr.CompleteTime,'') As Inspection_Completion_Time,  " & _
            " " & strValue & " " & _
            " Approved_by = (Case When QRHdr.recApproveDt is not null Then ISNULL(UMA.UserName,'') " & _
            "           When QRHdr.recApproveDt is null And QRHdr.Status in ('40','45','50','60','62','65') Then 'Pending'" & _
            "           Else '' End), " & _
            " ISNULL(sysStatus.MainDescr,'') As Inspection_Status,  " & _
            " ISNULL(Cust.DisplayName,'') as Customer,  " & _
            " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(VenAddr.DisplayName,'') as Vendor_Address, " & _
            " ISNULL(shQR.UserName,'') As QR, ISNULL(sdQR.UserName,'') as Inspector,  " & _
            " ISNULL(gActivity.MainDescr,'') As Activity,  " & _
            " Sample_Size = (CASE WHEN QRHdr.AQLFormula > 0 OR QRHdr.InspectionMode = 1 " & _
            "                   THEN ISNULL(SampleSizeDtl.MainDescr,'') + (CASE WHEN ISNULL(SampleSizeDtl.numVal1,0) > 0 Then ' (' + lTrim(Str(ISNULL(SampleSizeDtl.numVal1,0),10)) + ')' Else '' End) " & _
            "                   Else ISNULL(SampleSize.MainDescr,'') + (CASE WHEN ISNULL(SampleSize.numVal1,0) > 0 Then ' (' + lTrim(Str(ISNULL(SampleSize.numVal1,0),10)) + ')' Else '' End) " & _
            "               End),  " & _
            " Inspection_Level = (Case ISNULL(InsLvl.InspAbbrv,'') When '' Then ISNULL(InsLvl.InspDescr,'') Else ISNULL(InsLvl.InspAbbrv,'') End),  " & _
            " ISNULL(QLMajor.QualityLevel,'') As Quality_Level_Major,  " & _
            " ISNULL(QLMinor.QualityLevel,'') As Quality_Level_Minor, " & _
            " ISNULL(gmstTOI.MainDescr,'') As Type_Of_Inspection,  " & _
            " ISNULL(gmstIP.MainDescr,'') As Inspection_Plan,  " & _
            " ISNULL(gmstSP.MainDescr,'') As Sampling_Plan,  " & _
            " QRHdr.AvailableQty as Total_Available_Quantity, QRHdr.AllowedInspectionQty as Total_To_Inspect_Quantity, QRHdr.InspectedQty as Total_Inspected_Quantity, QRHdr.AcceptedQty as Total_Accepted_Quantity,  " & _
            " QRHdr.CartonsPacked as Total_Cartons_Packed, QRHdr.AllowedCartonInspection as Total_To_Inspect_Cartons, QRHdr.CartonsInspected as Total_Cartons_Inspected,  " & _
            " " & _
            " Critical_Defects_Allowed = (Case QRHdr.AQLFormula When 1 Then QRItem.CriticalDefectsAllowed Else QRHdr.CritialDefectsAllowed End),  " & _
            " Major_Defects_Allowed = (Case QRHdr.AQLFormula When 1 Then QRItem.MajorDefectsAllowed Else QRHdr.MajorDefectsAllowed End),  " & _
            " Minor_Defects_Allowed = (Case QRHdr.AQLFormula When 1 Then QRItem.MinorDefectsAllowed Else QRHdr.MinorDefectsAllowed End),  " & _
            " " & _
            " Total_Critical_Defect = (Case QRHdr.AQLFormula When 1 Then 0 Else QRHdr.CriticalDefect End),  " & _
            " Total_Major_Defect = (Case QRHdr.AQLFormula When 1 Then 0 Else QRHdr.MajorDefect End),  " & _
            " Total_Minor_Defect = (Case QRHdr.AQLFormula When 1 Then 0 Else QRHdr.MinorDefect End),  " & _
            " " & _
            " QRItem.prowId as _H_DtlId, QRItem.AvailableQty as Available_Item_Quantity, QRItem.AllowedInspectionQty as To_Inspect_Items, QRItem.InspectedQty as Items_Inspected, QRItem.AcceptedQty as Items_Accepted, " & _
            " QRItem.CartonsPacked as Item_Cartons_Packed, QRItem.AllowedCartonInspection as To_Inspect_Item_Cartons, QRItem.CartonsInspected as Item_Cartons_Inspected, " & _
            " QRItem.CriticalDefect as Item_Critical_Defect, QRItem.MajorDefect as Item_Major_Defect, QRItem.MinorDefect as Item_Minor_Defect, " & _
            " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As Buyer_PO_No, " & _
            " ISNULL(PO.FileNumber,'') AS FileNumber, ISNULL(PO.IIPONo,'') As Temporary_PO_No, PO.pRowID as PO_ID, " & _
            " PO.ReciptDate As Order_Receipt_Date, PO.BuyerPODt as Buyer_PO_Date, " & _
            " POStat.PurAmount As Vendor_Purchase_Order_Value, (ISNULL(Hdr.PurPrice,0)*ISNULL(Hdr.Qty,0)) As Vendor_Purchase_Order_Item_Value, "
        If blnShowCommercialInfo Then
            strQry &= " POStat.Amount As Purchase_Order_Value, (ISNULL(Hdr.Price,0)*ISNULL(Hdr.Qty,0)) As Purchase_Order_Item_Value, " & _
                " Hdr.DeliveryDt as Delivery_Date, Hdr.ConfirmDelDt as Confirm_Delivery_Date, " & _
                " Hdr.InDCDate as In_DC_Date, Hdr.InStoreDate as In_Store_Date, "
        Else
            strQry &= " 0 As Purchase_Order_Value, 0 As Purchase_Order_Item_Value, " & _
                " Convert(datetime, null) As Delivery_Date, Convert(datetime, null) As Confirm_Delivery_Date, " & _
                " Convert(datetime, null) As In_DC_Date, Convert(datetime, null) As In_Store_Date, "
        End If
        strQry &= " ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As Shipment_Target_Date, " & _
            " Hdr.ExFactory as Ex_Factory_Date, POTnA.EstimatedDt as Activity_Target_Date, " & _
            " ISNULL(Hdr.HotStatus,0) As _IMG_HotStatus, ISNULL(Hdr.pRowID,'') As _H_IMG_HotStatus, " & _
            " ISNULL(Hdr.CustomerItemRef,'') As Customer_Item_Reference, " & _
            " ISNULL(Hdr.CustomerItemRef2,'') As Customer_Article_No, " & _
            " ISNULL(Hdr.VendorItemRef,'') As Vendor_Item_Reference, " & _
            " " & _
            " ISNULL(DtlItm.IntroCode2, '') As IntroCode2, ISNULL(DtlItm.ItemBriefDescr,'') as ItemBriefDescr, ISNULL(DtlItm.HSCode,'') as HSCode," & _
            " ISNULL(GenSeason.MainDescr,'') As SeasonDescr, ISNULL(GenTheme.MainDescr,'') As ThemeDescr, " & _
            " ISNULL(GenBrand.MainDescr,'') As BrandDescr, ISNULL(GenClass.MainDescr,'') As ClassificationDescr, " & _
            " ISNULL(GenFab.MainDescr,'') As FabricationProcedureDescr, ISNULL(GenFunction.MainDescr,'') As FunctionDescr, ISNULL(GenSize.MainDescr,'') As SizeGroupDescr, " & _
            " " & _
            " Dtl.OrderQty as Order_Quantity, ISNULL(DtlItm.ItemNo,'') As Item_No, ISNULL(gdP.MainDescr,'') As Product, ISNULL(gdColor.MainDescr,'') As Color_, " & _
            " PO_Status = (Case " & _
            "           When (PO.Status = '50' And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50 Then 'Cancel' " & _
            "           When (PO.Status = '65' And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65 Then 'Close' " & _
            "           When (PO.Status = '20' And ISNULL(Hdr.Status,0) in (0,20) ) Or (PO.Status in ('00','20','70') And ISNULL(Hdr.Status,0) = 20) Then 'On Hold' " & _
            "           When (PO.Status = '00' And " & IIf(IsPOApprovalEnabled, "1", "0") & " > 0) Then 'On Hold' " & _
            "           Else 'In-progress' " & _
            "       End), " & _
            " Color_Code = (Case PO.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End), " & _
            " Order_Type = (Case PO.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
            " " & _
            " POStat.NoOfSKU As Number_of_Items, " & _
            " Purchase_Order_CBM = (Case When ISNULL(PO.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(PO.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Weight = (Case When ISNULL(PO.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(PO.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(PO.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " Purchase_Order_Item_CBM = (Case When ISNULL(Hdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Item_Weight = (Case When ISNULL(Hdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(Hdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(GenPrjName.MainDescr,'') as Project_Name, ISNULL(gdPOCategory.MainDescr,'') As PO_Category , " & _
            " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)) As ETD," & _
            " ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt) as Latest_Delivery_Date, " & _
            " ISNULL(Team.TeamDescr,'') as Team_, ISNULL(teamCo.UserName,'') as Coordinator_, ISNULL(umMR.UserName,'') as MR, " & _
            " dbo.GetQRFeedbackComments(QRHdr.pRowID) As Feedback_Comments, " & _
            " ISNULL(gdDept.MainDescr,'') as Buyer_Department, " & _
            " ISNULL(gdPOQAStatus.MainDescr,'[Not Selected]') As PO_QA_Status, " & _
            " ISNULL(QRHdr.POQAStatusChangeID,'') as _H_POQAStatusChangedID,  " & _
            "ISNULL(QRHdr.InspectionVersion,0) As InspectionVersion, ISNULL(QRHdr.InspectionMode,0) As InspectionMode," & _
            " Reason_for_Status_Change = Case when QRHdr.POQAStatusChangeID is not null then ISNULL(gdStatusReasonChange.Maindescr,'') " & _
            "                  Else QRHdr.POQAStatusChangeDescr End,  "
        '" Isnull(CONVERT(INT, vwAvailQty.Col_Available),'') as COL_Available,Isnull(CONVERT(INT, vwAvailQty.BAL_Available),'')as BAL_Available," & _
        '" Isnull(CONVERT(INT, vwAvailQty.SAV_Available),'')as SAV_Available,Isnull(CONVERT(INT, vwAvailQty.MAN_Available),'')as MAN_Available, " & _
        '" Isnull(CONVERT(INT, vwAvailQty.ONT_Available),'')as ONT_Available,Isnull(CONVERT(INT, vwAvailQty.DUP_Available),'')as DUP_Available, " & _
        '" (Select  CONVERT(INT, Col_inspected) from TrackingItemsModified1(Hdr.pRowID,Dtl.pRowID,QRItem.pRowID)) COL_Inspected," & _
        '" (Select  CONVERT(INT, BAL_inspected) from TrackingItemsModified1(Hdr.pRowID,Dtl.pRowID,QRItem.pRowID)) BAL_Inspected," & _
        '" (Select  CONVERT(INT, SAV_inspected) from TrackingItemsModified1(Hdr.pRowID,Dtl.pRowID,QRItem.pRowID))SAV_Inspected, " & _
        '" (Select  CONVERT(INT, MAN_inspected) from TrackingItemsModified1(Hdr.pRowID,Dtl.pRowID,QRItem.pRowID))MAN_Inspected," & _
        '" (Select  CONVERT(INT,ONT_inspected) from TrackingItemsModified1(Hdr.pRowID,Dtl.pRowID,QRItem.pRowID))ONT_Inspected," & _
        '" (Select  CONVERT(INT,DUP_inspected) from TrackingItemsModified1(Hdr.pRowID,Dtl.pRowID,QRItem.pRowID)) DUP_Inspected " & _

        '' Change By Virendra Singh Date: 14-04-2015
        strQry &= " Isnull(CONVERT(INT, vwAvailQty.Col_Available),'') as COL_Inspected,Isnull(CONVERT(INT, vwAvailQty.BAL_Available),'')as BAL_Inspected, " & _
                 "Isnull(CONVERT(INT, vwAvailQty.SAV_Available),'')as SAV_Inspected,Isnull(CONVERT(INT, vwAvailQty.MAN_Available),'')as MAN_Inspected,  " & _
                 " Isnull(CONVERT(INT, vwAvailQty.ONT_Available),'')as ONT_Inspected,Isnull(CONVERT(INT, vwAvailQty.DUP_Available),'')as DUP_Inspected, " & _
                 "Round(ISNULL((select OrderQty from POItemHdrShipToDtl where POItemHdrID=Hdr.pRowID and ShipToID='DEL0000019'),0),0) COL_Available, " & _
                 "Round(ISNULL((select OrderQty from POItemHdrShipToDtl where POItemHdrID=Hdr.pRowID and ShipToID='DEL0000020'),0),0) BAL_Available, " & _
                 "Round(ISNULL((select OrderQty from POItemHdrShipToDtl where POItemHdrID=Hdr.pRowID and ShipToID='DEL0000021'),0),0) SAV_Available,  " & _
                 "Round(ISNULL((select OrderQty from POItemHdrShipToDtl where POItemHdrID=Hdr.pRowID and ShipToID='DEL0000022'),0),0) MAN_Available, " & _
                 "Round(ISNULL((select OrderQty from POItemHdrShipToDtl where POItemHdrID=Hdr.pRowID and ShipToID='DEL0000023'),0),0) ONT_Available, " & _
                 "Round(ISNULL((select OrderQty from POItemHdrShipToDtl where POItemHdrID=Hdr.pRowID and ShipToID='DEL0000024'),0),0) DUP_Available,  "

        strQry &= " DtlItm.ItemDescr, "

        '' Pallet Measurements
        strQry &= " " & _
            " dbo.GetValueOnPosition(Hdr.PalletDimn,'x',2) + (Case When Left(ltrim(ISNULL(Hdr.PalletDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Pallet_SpecificationL, " & _
            " dbo.GetValueOnPosition(Hdr.PalletDimn,'x',2) + (Case When Left(ltrim(ISNULL(Hdr.PalletDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Pallet_SpecificationB, " & _
            " dbo.GetValueOnPosition(Hdr.PalletDimn,'x',2) + (Case When Left(ltrim(ISNULL(Hdr.PalletDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Pallet_SpecificationH, " & _
            "  (Case When ISNULL(Hdr.PalletWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.PalletWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(Hdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) As PKG_Me_Pallet_SpecificationWt," & _
            " (Case When ISNULL(Hdr.PalletCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.PalletCBM,0),12,3))) Else '' End) As PKG_Me_Pallet_SpecificationCBM, " & _
            " ISNULL(Hdr.PalletQty,0) As PKG_Me_Pallet_SpecificationQty, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingL,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingL,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Pallet_FindingL, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingB,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingB,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Pallet_FindingB, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingH,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingH,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Pallet_FindingH, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingWt,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingWt,0),12,3) Else '' End As PKG_Me_Pallet_FindingWt, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingCBM,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingCBM,0),12,3) Else '' End As PKG_Me_Pallet_FindingCBM, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingQty,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingQty,0),12,3) Else '' End As PKG_Me_Pallet_FindingQty, " & _
            " "

        '' Master Measurements
        strQry &= " " & _
            " dbo.GetValueOnPosition(Hdr.OPDescr,'x',2) + (Case When Left(ltrim(ISNULL(Hdr.OPDescr,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Master_SpecificationL, " & _
            " dbo.GetValueOnPosition(Hdr.OPDescr,'x',3) + (Case When Left(ltrim(ISNULL(Hdr.OPDescr,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Master_SpecificationB, " & _
            " dbo.GetValueOnPosition(Hdr.OPDescr,'x',4) + (Case When Left(ltrim(ISNULL(Hdr.OPDescr,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Master_SpecificationH, " & _
            " (Case When ISNULL(Hdr.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.OPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(Hdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) As PKG_Me_Master_SpecificationWt," & _
            " (Case When ISNULL(Hdr.OPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.OPCBM,0),12,3))) Else '' End) As PKG_Me_Master_SpecificationCBM, " & _
            " ISNULL(Hdr.OPQty,0) As PKG_Me_Master_SpecificationQty, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Master_FindingL,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Master_FindingL,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Master_FindingL, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Master_FindingB,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Master_FindingB,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Master_FindingB, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Master_FindingH,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Master_FindingH,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Master_FindingH, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Master_FindingWt,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Master_FindingWt,0),12,3) Else '' End As PKG_Me_Master_FindingWt, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Master_FindingCBM,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Master_FindingCBM,0),12,3) Else '' End As PKG_Me_Master_FindingCBM, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Master_FindingQty,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Master_FindingQty,0),12,3) Else '' End As PKG_Me_Master_FindingQty, " & _
            "  "

        '' Inner Measurements
        strQry &= " " & _
            " dbo.GetValueOnPosition(Hdr.IPDimn,'x',2) + (Case When Left(ltrim(ISNULL(Hdr.IPDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Inner_SpecificationL, " & _
            " dbo.GetValueOnPosition(Hdr.IPDimn,'x',3) + (Case When Left(ltrim(ISNULL(Hdr.IPDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Inner_SpecificationB, " & _
            " dbo.GetValueOnPosition(Hdr.IPDimn,'x',4) + (Case When Left(ltrim(ISNULL(Hdr.IPDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Inner_SpecificationH, " & _
            " (Case When ISNULL(Hdr.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.IPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(Hdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) As PKG_Me_Inner_SpecificationWt," & _
            " (Case When ISNULL(Hdr.IPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.IPCBM,0),12,3))) Else '' End) As PKG_Me_Inner_SpecificationCBM, " & _
            " ISNULL(Hdr.IPQty,0) As PKG_Me_Inner_SpecificationQty, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingL,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingL,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Inner_FindingL, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingB,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingB,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Inner_FindingB, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingH,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingH,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Inner_FindingH, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingWt,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingWt,0),12,3) Else '' End As PKG_Me_Inner_FindingWt, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingCBM,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingCBM,0),12,3) Else '' End As PKG_Me_Inner_FindingCBM, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingQty,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingQty,0),12,3) Else '' End As PKG_Me_Inner_FindingQty, " & _
            "  "

        '' Item Measurements
        strQry &= " " & _
            " dbo.GetValueOnPosition(Hdr.IDimn,'x',2) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Unit_SpecificationL, " & _
            " dbo.GetValueOnPosition(Hdr.IDimn,'x',3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Unit_SpecificationB, " & _
            " dbo.GetValueOnPosition(Hdr.IDimn,'x',4) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) As PKG_Me_Unit_SpecificationH, " & _
            " (Case When ISNULL(Hdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(Hdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) As PKG_Me_Unit_SpecificationWt," & _
            " (Case When ISNULL(Hdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.CBM,0),12,3))) Else '' End) As PKG_Me_Unit_SpecificationCBM, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingL,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingL,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Unit_FindingL, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingB,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingB,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Unit_FindingB, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingH,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingH,0),12,3) + (Case When Left(ltrim(ISNULL(Hdr.IDimn,'A')),1) = '0' Then ' inches' Else ' cms' End) Else '' End As PKG_Me_Unit_FindingH, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingWt,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingWt,0),12,3) Else '' End As PKG_Me_Unit_FindingWt, " & _
            " Case When ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingCBM,0) > 0 Then STR(ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingCBM,0),12,3) Else '' End As PKG_Me_Unit_FindingCBM " & _
            " "
        ' --------------------------------------------------------------------- "

        strQry &= " From QRPOItemDtl QRItem " & _
          " Inner Join QRPOItemHdr on QRPOItemHdr.pRowID = QRItem.QRPOItemHdrID " & _
          " Inner Join QRFeedbackHdr QRHdr on QRHdr.pRowID = QRPOItemHdr.QRHdrID " & _
          " Left Join QRPOItemDtl0 QRItem0 on QRItem0.QRHdrID = QRHdr.pRowID AND QRItem0.QRPOItemDtlID = QRItem.pRowID " & _
          " Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
          " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.POItemhdrID  " & _
          " Inner Join POHdr PO on PO.pRowID = Hdr.POID  " & _
          " Inner Join POStat on POStat.POID = PO.pRowID " & _
          " Left Join vwPortWiseQtyAvail vwAvailQty on vwAvailQty.QRHdrId=QRHdr.pRowID and vwAvailQty.QrPoItemDtlID=QRItem.pRowID " & _
          " Left Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
          " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
          " Left join GenMst GenSeason On GenSeason.pGenRowID = DtlItm.SeasonID " & _
          " Left join GenMst GenTheme On GenTheme.pGenRowID = DtlItm.ThemeID " & _
          " Left join GenMst GenBrand On GenBrand.pGenRowID = DtlItm.BrandID " & _
          " Left join GenMst GenClass On GenClass.pGenRowID = DtlItm.ClassificationID " & _
          " Left join GenMst GenFunction On GenFunction.pGenRowID = DtlItm.FunctionID " & _
          " Left join GenMst GenFab On GenFab.pGenRowID = DtlItm.FabricationProcedureID " & _
          " Left join GenMst GenSize On GenSize.pGenRowID = ISNULL(Hdr.SizeGroupID, DtlItm.SizeGroupID)" & _
          " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
          " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
          " Left Join AssoAddress VenAddr On VenAddr.prowId = QRHdr.VendorAddress and AssoMainID='02' " & _
          " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = PO.DeptID " & _
          " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID  " & _
          " Left Join TeamHdr Team On Team.pRowID = PO.TeamID " & _
          " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
          " Left Join SubTeamHeader umMR on umMR.pRowID = PO.MRTeam " & _
          " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
          " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
          " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityID " & _
          " Left Join GenMst SampleSize On SampleSize.pGenRowID = QRHdr.SampleCodeID " & _
          " Left Join GenMst SampleSizeDtl On SampleSizeDtl.pGenRowID = ISNULL(QRPOItemHdr.SampleCodeID,ISNULL(QRItem.SampleCodeID,QRItem0.WorkmanShip_SampleSizeID)) " & _
          " Left Join GenMst gdColor On gdColor.pGenRowID = Dtl.ColorID " & _
          " Left Join GenMst gdP on gdP.pGenRowID = DtlItm.ProdID " & _
          " Left Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
          " Left Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
          " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
          " Left Join InsplvlHdr InsLvl On InsLvl.pRowId = QRHdr.InspectionLevel " & _
          " Left Join QualityLevel QLMajor On QLMajor.pRowId = QRHdr.QLMajor " & _
          " Left Join QualityLevel QLMinor On QLMinor.pRowId = QRHdr.QLMInor " & _
          " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = PO.POLevelID " & _
          " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = PO.ProjectName " & _
          " Left Join genmst gmstTOI On gmstTOI.pgenrowid = QRHdr.TypeofInspection " & _
          " Left Join genmst gmstIP On gmstIP.pgenrowid = QRHdr.InspectionPlan " & _
          " Left Join genmst gmstSP On gmstSP.pgenrowid = QRHdr.SamplingPlan " & _
          " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID = PO.POCatgID " & _
          " Left Join GenMst gdPOQAStatus On gdPOQAStatus.GenID='360' And gdPOQAStatus.pGEnRowID = QRHdr.POQAStatusID " & _
          " Left Join GenMst gdStatusReasonChange On gdStatusReasonChange.GenID='365' And gdStatusReasonChange.pGenRowID = QRHdr.POQAStatusChangeID " & _
          " Left Join UserMaster UMA on UMA.pUserID=QRHdr.RecApproveUser " & _
          " Where 1=1 "
        strQry &= " And " & POFxn.GetUserInPOTeamCount(, "PO", ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "

        ' -- Quick Search ----------------------------------------
        If Trim(arrParamString(48)) <> "" Then
            strValue = Trim(arrParamString(48))
            strQry &= " And ( ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(VenAddr.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(QRHdr.VendorContact,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(VenAddr.Address,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(sdQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(gActivity.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(InsLvl.InspDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(InsLvl.InspAbbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(QLMajor.QualityLevel,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(QLMinor.QualityLevel,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(DtlItm.ItemDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(DtlItm.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.ItemSet,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemRef,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemRef2,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.VendorItemRef,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.UPCNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.BuyerPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.IIPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.pRowID,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.pRowID,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdColor.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
        End If
        ' --------------------------------------------------------

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 98, 99, 108, 109           ' 1 - Inspection Period; 98 - Date of Modified; 99 - Date of Creation; 108 - Intimation Send; 109 - Intimation Accepted
                strValue = IIf(Val(arrParamString(24)) = 109, "VendorAcceptanceOn", IIf(Val(arrParamString(24)) = 108, "VendorAcceptanceIntimation", IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 3, "recApproveDt", "InspectionDt")))))
                strQry &= " And QRHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, QRHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 6, 7                   ' 6 - PO Receiving Period; 7 - Buyer PO Date
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                strQry &= " And PO." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, PO." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 11, 12, 13, 14, 15, 17, 18
                If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    strValue = "ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt))"
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    strValue = "ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "Hdr.ExtendedDt"
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "Hdr.ExFactory"
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "Hdr.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "Hdr.DeliveryDt"
                End If
                strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 16                     ' 16 - Shipment Planned for
                strQry &= " And Hdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                    "   Where vslItm.POItemHdrRowID = Hdr.pRowID " & _
                    "       And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                    "   ) "

            Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                strValue = IIf(Val(arrParamString(24)) < 50, "POTnA.EstimatedDt", "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)")
                If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                Else
                    strValue1 = ""
                End If

                strQry &= " And Dtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "   Where POTnA.POItemDtlRowID = Dtl.pRowID " & _
                    "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                    "       " & strValue1 & " " & _
                    "   ) "


            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Activity --------------------------------------------
        If Trim(arrParamString(25)) <> "" Then strQry &= " and QRHdr.ActivityID = '" & Trim(arrParamString(25)) & "' "
        ' -- End - Activity --------------------------------------

        ' -- QR Status -------------------------------------------
        If Trim(arrParamString(26)) <> "" AndAlso Val(arrParamString(26)) < 999 Then ' Tej pls Review by UJ
            If Val(arrParamString(26)) = 994 Then           ' Close, i.e., Aborted, Accepted, Rejected
                strQry &= " And CONVERT(int,QRHdr.Status) in (20, 40, 45, 50, 60, 62, 65) "
            ElseIf Val(arrParamString(26)) = 995 Then       ' Rejected
                strQry &= " And CONVERT(int,QRHdr.Status) IN (60, 62, 65) "
            ElseIf Val(arrParamString(26)) = 996 Then       ' Accepted (w/wo Deviation)
                strQry &= " And CONVERT(int,QRHdr.Status) IN (40, 45, 50) "
            ElseIf Val(arrParamString(26)) = 997 Then       ' Approved
                strQry &= " And QRHdr.recApproveDt IS NOT NULL "
            ElseIf Val(arrParamString(26)) = 998 Then       ' Pending for Approval
                strQry &= " And QRHdr.recApproveDt IS NULL AND CONVERT(int,QRHdr.Status) in (40, 45, 50, 60, 62, 65) "

            ElseIf Val(arrParamString(26)) > 905 And Val(arrParamString(26)) < 920 Then       ' Intimation And Acceptance
                ' 906 - Intimation Sent, Report yet Not Accepted
                ' 907 - Vendor Acceptance Overdue even after 48 hrs
                ' 909 - Vendor Acceptance Pending, Intimation Sent in less than 48
                ' 916 - Inspection Report Accepted
                ' 917 - Inspection Report Auto Accepted on behalf of Vendor
                ' 919 - Inspection Report Accepted by Vendor

                strQry &= " AND CONVERT(int,QRHdr.Status) in (20, 40, 45, 50, 60, 62, 65) "
                strQry &= " And QRHdr.VendorAcceptanceIntimation IS NOT NULL "
                If Val(arrParamString(26)) > 915 Then       '' Accepted
                    strQry &= " And QRHdr.VendorAcceptanceOn IS NOT NULL "
                    If Val(arrParamString(26)) = 917 Then       '' Accepted by Inspector
                        strQry &= " And QRHdr.VendorAppectanceByID IS NOT NULL "
                    ElseIf Val(arrParamString(26)) = 919 Then   '' Accepted by Vendor
                        strQry &= " And QRHdr.VendorAppectanceByID IS NULL "
                    End If
                Else                                        '' Not Accepted
                    strQry &= " And QRHdr.VendorAcceptanceOn IS NULL "
                    If Val(arrParamString(26)) = 907 Then       '' Acceptance Overdue
                        strQry &= " And DATEDIFF(hh,QRHdr.VendorAcceptanceIntimation,getdate()) > " & Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration")) & " "
                    ElseIf Val(arrParamString(26)) = 909 Then       '' Acceptance Pending, but Not Due
                        strQry &= " And DATEDIFF(hh,QRHdr.VendorAcceptanceIntimation,getdate()) <= " & Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration")) & " "
                    End If
                End If

            ElseIf Val(arrParamString(26)) = 0 Then         ' Open
                strQry &= " And CONVERT(int,QRHdr.Status) IN (0, 10, 30) "
            Else                                            ' Status
                strQry &= " And CONVERT(int,QRHdr.Status) = " & Val(arrParamString(26)) & " "
            End If
        End If
        ' -- End - QR Status -------------------------------------

        ' -- PO Status -------------------------------------------
        Select Case Val(arrParamString(27))
            Case 8                     ' 8 - Open
                strQry &= " And (Convert(int,PO.Status) = " & IIf(IsPOApprovalEnabled, 70, 0) & " AND Hdr.Status = 0) "
            Case 20                     ' 20 - Hold
                strQry &= " And ( (Convert(int,PO.Status) in (20" & IIf(IsPOApprovalEnabled, ",0", "") & ") And ISNULL(Hdr.Status,0) in (0,20) ) Or (Convert(int,PO.Status) in (0,20,70) And ISNULL(Hdr.Status,0) = 20) ) "
            Case 10                     ' 10 - Pending for Approval
                strQry &= " And (Convert(int,PO.Status) in (0) AND Hdr.Status <= 20) "
            Case 70                     ' 70 - Approved
                strQry &= " And (Convert(int,PO.Status) in (70) AND Hdr.Status <= 20) "
            Case 50                     ' 50 - Cancelled
                strQry &= " And ((PO.Status = '50' And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50) "
            Case 65                     ' 65 - Closed
                strQry &= " And ( (PO.Status = '65' And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - PO Status -------------------------------------

        ' -- Comments --------------------------------------------
        If Val(arrParamString(28)) > 0 Then     ' Have comments
            strQry &= " And (Select Count(pRowID) from Comment c1 " & _
                " Where c1.ContextType = '71' And c1.ContextID = QRHdr.pRowID "
            If Val(arrParamString(28)) = 1 Then     ' Unread Only
                strQry &= " And c1.pRowID not in " & _
                    " (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "           Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') "
            End If
            strQry &= " ) > 0 "
        End If
        ' -- End - Comments --------------------------------------

        ' -- PO Level --------------------------------------------
        If Trim(arrParamString(29)) <> "" Then strQry &= " And PO.POLevelID = '" & Trim(arrParamString(29)) & "' "
        ' -- End - PO Level --------------------------------------

        ' -- Color Code ------------------------------------------
        If Val(arrParamString(30)) > 0 Then strQry &= " And PO.ColorID = " & (Val(arrParamString(30)) - 1) & " "
        ' -- End - Color Code ------------------------------------

        ' -- PO QA Status ----------------------------------------
        If Trim(arrParamString(31)) <> "" Then strQry &= " and QRHdr.POQAStatusID = '" & Trim(arrParamString(31)) & "' "
        ' -- End - PO QA Status ----------------------------------

        ' -- Role ----------------------------------------
        Select Case Val(arrParamString(32))
            Case 1          ' Me As QR Team
                strQry &= " and QRHdr.QRID in (Select std.SubTeamHdrID From SubTeamDtl std " & _
                    " Where std.SubTeamHdrID = QRHdr.QRID And std.UserID = '" & Trim(UserID) & "') "

            Case 2          ' Me As Inspector
                strQry &= " and sdQR.UserID = '" & Trim(UserID) & "' "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - PO QA Status ----------------------------------

        '' -- Items in Inspection Report --------------------------
        'If Val(arrParamString(33)) > 0 Then
        '    strQry &= " And QRHdr.pRowID " & IIf(Val(arrParamString(33)) = 2, "not in", "in") & " " & _
        '        " (Select cQRDtl.QRHdrID from QRPOItemDtl cQRDtl " & _
        '        " Where cQRDtl.QRHdrID = QRHdr.pRowID ) "
        'End If
        '' -- End - Items -----------------------------------------

        ' -- Having Defects ---------------------------------------
        strValue1 = ""
        Select Case Val(arrParamString(35))
            Case 1          ' Have Critical Defects
                strValue1 = " AND ISNULL(QRDCL.CriticalDefect,0) > 0 "
            Case 2          ' Have Major Defects
                strValue1 = " AND ISNULL(QRDCL.MajorDefect,0) > 0 "
            Case 3          ' Have Minor Defects
                strValue1 = " AND ISNULL(QRDCL.MinorDefect,0) > 0 "
            Case 9          ' Have Any Defects
                strValue1 = " AND ISNULL(QRDCL.CriticalDefect,0) + ISNULL(QRDCL.MajorDefect,0) + ISNULL(QRDCL.MinorDefect,0) > 0 "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        '' Defect Group
        strValue1 &= FrontObject.GetMultiSelectionHelp("ISNULL(DM.DCLTypeID,QRDCL.DCLTypeID)", Trim(arrParamString(117)))

        '' Defect
        strValue1 &= FrontObject.GetMultiSelectionHelp("DM.pRowID", Trim(arrParamString(118)))

        If Trim(strValue1) <> "" Then
            strQry &= " And QRPOItemHdr.pRowID in " & _
                " (Select QRDCL.QRPOItemHdrID from QRAuditBatchDetails QRDCL " & _
                "   LEFT JOIN DefectMaster DM on DM.pRowID = QRDCL.DefectID " & _
                "   Where QRDCL.QRPOItemHdrID = QRPOItemHdr.pRowID " & Trim(strValue1) & ") "
        End If

        ' -- End - Having Defects --------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Item ID
        If Trim(arrParamString(80)) <> "" Then strQry &= " And Dtl.ItemID = '" & Trim(arrParamString(80)) & "' "

        ' Customer, Buyer, Department, Customer Country
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.CustomerID", Trim(arrParamString(81)))
        strQry &= FrontObject.GetMultiSelectionHelp("PO.BuyerID", arrParamString(83))
        strQry &= FrontObject.GetMultiSelectionHelp("PO.DeptID", arrParamString(84))
        strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "QRHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = QRHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Location; Zone
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorID", Trim(arrParamString(82)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorContact", Trim(arrParamString(86)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorAddress", Trim(arrParamString(87)))
        strQry &= FrontObject.GetMultiSelectionHelp("VenAddr.ZoneID", Trim(arrParamString(88)))

        ' Product Category, Sub Category, Product
        strQry &= FrontObject.GetMultiSelectionHelp("gdC.pGenRowID", Trim(arrParamString(89)))
        strQry &= FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", Trim(arrParamString(90)))
        strQry &= FrontObject.GetMultiSelectionHelp("gdP.pGenRowID", Trim(arrParamString(91)))

        ' Team, MR
        strQry &= FrontObject.GetMultiSelectionHelp("PO.TeamID", Trim(arrParamString(92)))
        strQry &= FrontObject.GetMultiSelectionHelp("PO.MRTeam", Trim(arrParamString(93)))

        ' QR, Inspector
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.QRID", Trim(arrParamString(94)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectorID", Trim(arrParamString(95)))

        ' LR, Q P A
        strQry &= FrontObject.GetMultiSelectionHelp("PO.LRID", Trim(arrParamString(96)))
        strQry &= FrontObject.GetMultiSelectionHelp("PO.QPAID", Trim(arrParamString(97)))

        ' Season, Season + Part 
        strQry &= FrontObject.GetMultiSelectionHelp("PO.SeasonID", Trim(arrParamString(98)))
        strQry &= FrontObject.GetMultiSelectionHelp("PO.SeasonID + ')SI(' + ISNULL(DtlItm.IntroCode2,'')", Trim(arrParamString(99)))

        ' PO Level, Project Name
        strQry &= FrontObject.GetMultiSelectionHelp("PO.POLevelID", Trim(arrParamString(100)))
        strQry &= FrontObject.GetMultiSelectionHelp("PO.ProjectName", Trim(arrParamString(101)))

        ' Theme, Brand, Classification
        strQry &= FrontObject.GetMultiSelectionHelp("DtlItm.ThemeID", Trim(arrParamString(102)))
        strQry &= FrontObject.GetMultiSelectionHelp("DtlItm.BrandID", Trim(arrParamString(103)))
        strQry &= FrontObject.GetMultiSelectionHelp("DtlItm.ClassificationID", Trim(arrParamString(104)))

        ' Base Material Category      
        strQry &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(105)), "DtlItm.pRowID in (Select im.ItemID From vwItemMstMaterials im " & _
            " Inner Join MaterialMst mm On mm.pRowID = im.MaterialID " & _
            " Where im.ItemID = DtlItm.pRowID ##WHERE## )")

        ' Base Material    
        strQry &= FrontObject.GetMultiSelectionHelp("im.MaterialID", Trim(arrParamString(106)), "DtlItm.pRowID in (Select im.ItemID From vwItemMstMaterials im " & _
            " Where im.ItemID = DtlItm.pRowID ##WHERE## )")

        ' Production Route, Composition, Quaoty Category
        strQry &= FrontObject.GetMultiSelectionHelp("DtlItm.TnAID", Trim(arrParamString(107)))
        strQry &= FrontObject.GetMultiSelectionHelp("DtlItm.ComposID", Trim(arrParamString(108)))
        strQry &= FrontObject.GetMultiSelectionHelp("DtlItm.QCatgID", Trim(arrParamString(109)))

        ' Activity, QL Major; QL Minor; Inspection Level
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.ActivityID", Trim(arrParamString(110)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.QLMajor", Trim(arrParamString(111)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.QLMInor", Trim(arrParamString(112)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectionLevel", Trim(arrParamString(113)))

        ' Type Of Inspection, Inspection Plan, Sampling Plan
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.TypeofInspection", Trim(arrParamString(114)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectionPlan", Trim(arrParamString(115)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.SamplingPlan", Trim(arrParamString(116)))

        '' Defect Group
        '' strQry &= FrontObject.GetMultiSelectionHelp("ISNULL(DM.DCLTypeID,QRDCL.DCLTypeID)", arrParamString(117))
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        ' Order By
        strQry &= "Order By QRHdr.InspectionDt, QRHdr.pRowID "
        '------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        dtRep = ds.Tables(0)
        ' ==============================================================================================

        If dtUserColumnName.Select("Substring(FieldName,1,8)='QRParam_'").Length < 1 Then
            QRInspectionListing120 = dtRep
            Exit Function
        End If

        ' == Populate Data for QR Parameters ===========================================================
        For intRowLoop = 0 To dtRep.Rows.Count - 1

            ' Populate Quality Parameters
            If dtUserColumnName.Select("Substring(FieldName,1,8)='QRParam_'").Length > 0 Then
                QRInspectionListing120_Populate_QRParamDetail(dtRep.Rows(intRowLoop), strSelectedActivityList)
            End If
        Next
        ' ==============================================================================================

        QRInspectionListing120 = dtRep
    End Function
    Private Sub QRInspectionListing120_Populate_QRParamDetail(ByRef drQR120 As DataRow, ByVal sSelectedActivityList As String)
        Dim intColLoop As Integer
        Dim sSql, sQualityParameterID, sValue As String

        If Trim(sSelectedActivityList) = "" Then Exit Sub

        ' == Load Data for PO T n A into Activity Columns ==============================================
        sSql = " SELECT ISNULL(QRParam.pRowID,'') As pRowID, QRParam.QualityParameterID, " & _
            " ISNULL(gm.MainDescr,'') As Name, ISNULL(gm.Abbrv,'') As Caption, " & _
            " ISNULL(gm.chrVal2,'') As OptionValue, " & _
            " ISNULL(gm.numVal1,0) As PromptType, ISNULL(gm.numVal2,0) As Position, " & _
            " ISNULL(QRParam.IsApplicable,0) As IsApplicable, ISNULL(QRParam.OptionSelected,0) As OptionSelected, " & _
            " ISNULL(QRParam.Remarks,'') As Remarks  " & _
            " FROM GenMst gm " & _
            " INNER JOIN QRQualiltyParameterFields QRParam on QRParam.QualityParameterID = gm.pGenRowID " & _
            " WHERE gm.GenId = '555' And QRParam.QRHdrID = '" & Trim(drQR120.Item("_H_pRowID")) & "' " & _
            "    AND (ISNULL(QRParam.QRPOItemHdrID,'') = '' OR ISNULL(QRParam.QRPOItemHdrID,'') = '" & Trim(drQR120.Item("_H_QRPOItemHdrID")) & "') "

        If Trim(sSelectedActivityList) <> "" Then
            sSql &= " And QRParam.QualityParameterID in (" & Trim(sSelectedActivityList) & ")"
        Else : sSql &= " And 1=2 "
        End If
        ds = CommonFxn.GetData(sSql)
        ' ==============================================================================================

        ' == Populate Data for PO T n A into Activity Columns ==========================================
        For intColLoop = 0 To ds.Tables(0).Rows.Count - 1
            sQualityParameterID = Trim(ds.Tables(0).Rows(intColLoop).Item("QualityParameterID"))

            Try

                ' -- Applicability ---------------------------------------
                sValue = ""
                If Val(ds.Tables(0).Rows(intColLoop).Item("PromptType")) < 1 Then
                    sValue = IIf(Val(ds.Tables(0).Rows(intColLoop).Item("IsApplicable")) > 0, "Applicable", "Not Applicable")
                Else : sValue = IIf(Val(ds.Tables(0).Rows(intColLoop).Item("IsApplicable")) > 0, "Yes", "No")
                End If
                drQR120.Item("QRParam_IsApplicable_" & sQualityParameterID) = sValue
                ' --------------------------------------------------------

                ' -- Option Selected -------------------------------------
                sValue = ""
                If Val(ds.Tables(0).Rows(intColLoop).Item("IsApplicable")) > 0 Then
                    sValue &= FrontObject.FindFromRadioList(Trim(ds.Tables(0).Rows(intColLoop).Item("OptionValue")), Val(ds.Tables(0).Rows(intColLoop).Item("OptionSelected")), 0)
                End If
                drQR120.Item("QRParam_OptionSelected_" & sQualityParameterID) = sValue
                ' --------------------------------------------------------

                ' -- Remarks ---------------------------------------------
                drQR120.Item("QRParam_Remarks_" & sQualityParameterID) = Trim(ds.Tables(0).Rows(intColLoop).Item("Remarks"))
                ' --------------------------------------------------------

            Catch ex As Exception
            End Try

        Next
        ' ==============================================================================================

    End Sub
    Public Function QRInspectionListing120A() As DataTable
        Dim strValue, strValue1 As String
        strValue = ""
        strReportName = "Inspection Report Listing"
        blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
        IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                "                   Where ( (c1.ContextType = '71' And c1.ContextID = QRHdr.pRowID) ) " & _
                "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
                "       )) " & _
                " + ' of ' + " & _
                " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                "                   Where ( (c1.ContextType = '71' And c1.ContextID = QRHdr.pRowID) ) " & _
                "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If

        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
                "                           Where (e1.ContextType = '71' And e1.ContextID = QRHdr.pRowID) " & _
                "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If
        ' ==============================================================================================

        strQry = " Select QRHdr.pRowID as _H_pRowID, " & _
            " QRHdr.pRowID As Inspection_No, QRHdr.InspectionDt as Inspection_Date, " & _
            " QRHdr.recApproveDt As Approved_on,  " & _
            " " & strValue & " " & _
            " Approved_by = (Case When QRHdr.recApproveDt is not null Then ISNULL(UMA.UserName,'') " & _
            "           When QRHdr.recApproveDt is null And QRHdr.Status in ('40','45','50','60','62','65') Then 'Pending'" & _
            "           Else '' End), " & _
            " ISNULL(sysStatus.MainDescr,'') As Inspection_Status,  " & _
            " ISNULL(Cust.DisplayName,'') as Customer,  " & _
            " ISNULL(gmstTOI.MainDescr,'') as TypeofInspection,  " & _
            " ISNULL(gmstIP.MainDescr,'') as InspectionPlan,  " & _
            " ISNULL(gmstSP.MainDescr,'') as SamplingPlan,  " & _
            " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(VenAddr.DisplayName,'') as Vendor_Address, " & _
            " ISNULL(shQR.UserName,'') As QR, ISNULL(sdQR.UserName,'') as Inspector,  " & _
            " ISNULL(gActivity.MainDescr,'') As Activity,  " & _
            " Sample_Size = (Case QRHdr.AQLFormula When 1 Then ISNULL(SampleSizeDtl.MainDescr,'') Else ISNULL(SampleSize.MainDescr,'') End),  " & _
            " Inspection_Level = (Case ISNULL(InsLvl.InspAbbrv,'') When '' Then ISNULL(InsLvl.InspDescr,'') Else ISNULL(InsLvl.InspAbbrv,'') End),  " & _
            " ISNULL(QLMajor.QualityLevel,'') As Quality_Level_Major,  " & _
            " ISNULL(QLMinor.QualityLevel,'') As Quality_Level_Minor, " & _
            " QRHdr.AvailableQty as Total_Available_Quantity, QRHdr.AllowedInspectionQty as Total_To_Inspect_Quantity, QRHdr.InspectedQty as Total_Inspected_Quantity, QRHdr.AcceptedQty as Total_Accepted_Quantity,  " & _
            " QRHdr.CartonsPacked as Total_Cartons_Packed, QRHdr.AllowedCartonInspection as Total_To_Inspect_Cartons, QRHdr.CartonsInspected as Total_Cartons_Inspected,  " & _
            " " & _
            " Critical_Defects_Allowed = (Case QRHdr.AQLFormula When 1 Then QRItem.CriticalDefectsAllowed Else QRHdr.CritialDefectsAllowed End),  " & _
            " Major_Defects_Allowed = (Case QRHdr.AQLFormula When 1 Then QRItem.MajorDefectsAllowed Else QRHdr.MajorDefectsAllowed End),  " & _
            " Minor_Defects_Allowed = (Case QRHdr.AQLFormula When 1 Then QRItem.MinorDefectsAllowed Else QRHdr.MinorDefectsAllowed End),  " & _
            " " & _
            " Total_Critical_Defect = (Case QRHdr.AQLFormula When 1 Then 0 Else QRHdr.CriticalDefect End),  " & _
            " Total_Major_Defect = (Case QRHdr.AQLFormula When 1 Then 0 Else QRHdr.MajorDefect End),  " & _
            " Total_Minor_Defect = (Case QRHdr.AQLFormula When 1 Then 0 Else QRHdr.MinorDefect End),  " & _
            " " & _
            " QRItem.prowId as _H_DtlId, QRItem.AvailableQty as Available_Item_Quantity, QRItem.AllowedInspectionQty as To_Inspect_Items, QRItem.InspectedQty as Items_Inspected, QRItem.AcceptedQty as Items_Accepted, " & _
            " QRItem.CartonsPacked as Item_Cartons_Packed, QRItem.AllowedCartonInspection as To_Inspect_Item_Cartons, QRItem.CartonsInspected as Item_Cartons_Inspected, " & _
            " QRItem.CriticalDefect as Item_Critical_Defect, QRItem.MajorDefect as Item_Major_Defect, QRItem.MinorDefect as Item_Minor_Defect, " & _
            " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As Buyer_PO_No, " & _
            " ISNULL(PO.FileNumber,'') AS FileNumber, ISNULL(PO.IIPONo,'') As Temporary_PO_No, PO.pRowID as PO_ID, " & _
            " PO.ReciptDate As Order_Receipt_Date, PO.BuyerPODt as Buyer_PO_Date, " & _
            " POStat.PurAmount As Vendor_Purchase_Order_Value, (ISNULL(Hdr.PurPrice,0)*ISNULL(Hdr.Qty,0)) As Vendor_Purchase_Order_Item_Value, "
        If blnShowCommercialInfo Then
            strQry &= " POStat.Amount As Purchase_Order_Value, (ISNULL(Hdr.Price,0)*ISNULL(Hdr.Qty,0)) As Purchase_Order_Item_Value, " & _
                " Hdr.DeliveryDt as Delivery_Date, Hdr.ConfirmDelDt as Confirm_Delivery_Date, " & _
                " Hdr.InDCDate as In_DC_Date, Hdr.InStoreDate as In_Store_Date, "
        Else
            strQry &= " 0 As Purchase_Order_Value, 0 As Purchase_Order_Item_Value, " & _
                " Convert(datetime, null) As Delivery_Date, Convert(datetime, null) As Confirm_Delivery_Date, " & _
                " Convert(datetime, null) As In_DC_Date, Convert(datetime, null) As In_Store_Date, "
        End If
        strQry &= " ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As Shipment_Target_Date, " & _
            " Hdr.ExFactory as Ex_Factory_Date, POTnA.EstimatedDt as Activity_Target_Date, " & _
            " ISNULL(Hdr.HotStatus,0) As _IMG_HotStatus, ISNULL(Hdr.pRowID,'') As _H_IMG_HotStatus, " & _
            " ISNULL(Hdr.CustomerItemRef,'') As Customer_Item_Reference, " & _
            " ISNULL(Hdr.CustomerItemRef2,'') As Customer_Article_No, " & _
            " ISNULL(Hdr.VendorItemRef,'') As Vendor_Item_Reference, " & _
            " Dtl.OrderQty as Order_Quantity, ISNULL(DtlItm.ItemNo,'') As Item_No, ISNULL(gdProduct.MainDescr,'') As Product, ISNULL(gdColor.MainDescr,'') As Color_, " & _
            " PO_Status = (Case " & _
            "           When (PO.Status = '50' And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50 Then 'Cancel' " & _
            "           When (PO.Status = '65' And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65 Then 'Close' " & _
            "           When (PO.Status = '20' And ISNULL(Hdr.Status,0) in (0,20) ) Or (PO.Status in ('00','20','70') And ISNULL(Hdr.Status,0) = 20) Then 'On Hold' " & _
            "           When (PO.Status = '00' And " & IIf(IsPOApprovalEnabled, "1", "0") & " > 0) Then 'On Hold' " & _
            "           Else 'In-progress' " & _
            "       End), " & _
            " Color_Code = (Case PO.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End), " & _
            " Order_Type = (Case PO.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
            " " & _
            " POStat.NoOfSKU As Number_of_Items, " & _
            " Purchase_Order_CBM = (Case When ISNULL(PO.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(PO.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Weight = (Case When ISNULL(PO.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(PO.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(PO.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " Purchase_Order_Item_CBM = (Case When ISNULL(Hdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Item_Weight = (Case When ISNULL(Hdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(Hdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(gdPOCategory.MainDescr,'') As PO_Category , " & _
            " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)) As ETD," & _
            " ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt) as Latest_Delivery_Date, " & _
            " ISNULL(Team.TeamDescr,'') as Team_, ISNULL(teamCo.UserName,'') as Coordinator_, ISNULL(umMR.UserName,'') as MR, " & _
            " dbo.GetQRFeedbackComments(QRHdr.pRowID) As Feedback_Comments, " & _
            " ISNULL(gdDept.MainDescr,'') as Buyer_Department, " & _
            " ISNULL(gdPOQAStatus.MainDescr,'[Not Selected]') As PO_QA_Status, " & _
            " ISNULL(QRHdr.POQAStatusChangeID,'') as _H_POQAStatusChangedID, " & _
            " ISNULL(QRHdr.InspectionVersion,0) As InspectionVersion, ISNULL(QRHdr.InspectionMode,0) As InspectionMode, " & _
            " Reason_for_Status_Change = Case when QRHdr.POQAStatusChangeID is not null then ISNULL(gdStatusReasonChange.Maindescr,'') " & _
            "                   Else QRHdr.POQAStatusChangeDescr End  " & _
            " From QRFeedbackhdr QRHdr " & _
            " Inner Join QRPOItemDtl QRItem on QRItem.QRHdrID = QRHdr.pRowID " & _
            " Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
            " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID  " & _
            " Inner Join POHdr PO on PO.pRowID = Hdr.POID  " & _
            " Inner Join POStat on POStat.POID = PO.pRowID " & _
            " Left Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
            " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
            " Left join gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
            " Left Join genmst gmstTOI On gmstTOI.pgenrowid = QRHdr.TypeofInspection " & _
            " Left Join genmst gmstIP On gmstIP.pgenrowid = QRHdr.InspectionPlan " & _
            " Left Join genmst gmstSP On gmstSP.pgenrowid = QRHdr.SamplingPlan " & _
            " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
            " Left Join AssoAddress VenAddr On VenAddr.prowId = QRHdr.VendorAddress and AssoMainID='02' " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = PO.DeptID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID  " & _
            " Left Join TeamHdr Team On Team.pRowID = PO.TeamID " & _
            " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
            " Left Join SubTeamHeader umMR on umMR.pRowID = PO.MRTeam " & _
            " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
            " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
            " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityID " & _
            " Left Join GenMst SampleSize On SampleSize.pGenRowID = QRHdr.SampleCodeID " & _
            " Left Join GenMst SampleSizeDtl On SampleSizeDtl.pGenRowID = QRItem.SampleCodeID " & _
            " Left Join GenMst gdColor On gdColor.pGenRowID = Dtl.ColorID " & _
            " Left Join GenMst gdP on gdP.pGenRowID = DtlItm.ProdID " & _
            " Left Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
            " Left Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
            " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
            " Left Join InsplvlHdr InsLvl On InsLvl.pRowId = QRHdr.InspectionLevel " & _
            " Left Join QualityLevel QLMajor On QLMajor.pRowId = QRHdr.QLMajor " & _
            " Left Join QualityLevel QLMinor On QLMinor.pRowId = QRHdr.QLMInor " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = PO.POLevelID " & _
            " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID = PO.POCatgID " & _
            " Left Join GenMst gdPOQAStatus On gdPOQAStatus.GenID='360' And gdPOQAStatus.pGEnRowID = QRHdr.POQAStatusID " & _
            " Left Join GenMst gdStatusReasonChange On gdStatusReasonChange.GenID='365' And gdStatusReasonChange.pGenRowID = QRHdr.POQAStatusChangeID " & _
            " Left Join UserMaster UMA on UMA.pUserID=QRHdr.RecApproveUser " & _
            " Where 1=1 "
        strQry &= " And " & POFxn.GetUserInPOTeamCount(, "PO", ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "

        ' -- Quick Search ----------------------------------------
        If Trim(arrParamString(48)) <> "" Then
            strValue = Trim(arrParamString(48))
            strQry &= " And ( ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(VenAddr.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(VenAddr.Address,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(sdQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(gActivity.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(InsLvl.InspDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(InsLvl.InspAbbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(QLMajor.QualityLevel,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(QLMinor.QualityLevel,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(DtlItm.ItemDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(DtlItm.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.ItemSet,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemRef,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemRef2,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.VendorItemRef,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.UPCNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.BuyerPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.IIPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.pRowID,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.pRowID,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdColor.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
        End If
        ' --------------------------------------------------------

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 98, 99           ' 1 - Inspection Period; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 3, "recApproveDt", "InspectionDt")))
                strQry &= " And QRHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, QRHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 6, 7                   ' 6 - PO Receiving Period; 7 - Buyer PO Date
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                strQry &= " And PO." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, PO." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 11, 12, 13, 14, 15, 17, 18
                If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    strValue = "ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt))"
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    strValue = "ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "Hdr.ExtendedDt"
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "Hdr.ExFactory"
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "Hdr.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "Hdr.DeliveryDt"
                End If
                strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 16                     ' 16 - Shipment Planned for
                strQry &= " And Hdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                    "   Where vslItm.POItemHdrRowID = Hdr.pRowID " & _
                    "       And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                    "   ) "

            Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                strValue = IIf(Val(arrParamString(24)) < 50, "POTnA.EstimatedDt", "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)")
                If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                ElseIf InStr("--32--53--", Val(arrParamString(24))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                Else
                    strValue1 = ""
                End If

                strQry &= " And Dtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "   Where POTnA.POItemDtlRowID = Dtl.pRowID " & _
                    "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                    "       " & strValue1 & " " & _
                    "   ) "


            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Activity --------------------------------------------
        If Trim(arrParamString(25)) <> "" Then strQry &= " and QRHdr.ActivityID = '" & Trim(arrParamString(25)) & "' "
        ' -- End - Activity --------------------------------------

        ' -- QR Status -------------------------------------------
        If Val(arrParamString(31)) < 999 Then               ' All
            If Val(arrParamString(31)) = 994 Then           ' Close
                strQry &= " And QRHdr.Status in ('20','40','45','50','60','62','65') "
            ElseIf Val(arrParamString(31)) = 996 Then       ' Accepted (w/wo Deviation)
                strQry &= " And QRHdr.Status in ('40','45','50') "
            ElseIf Val(arrParamString(31)) = 997 Then       ' Approved
                strQry &= " And QRHdr.recApproveDt is not null "
            ElseIf Val(arrParamString(31)) = 998 Then       ' Pending for Approval
                strQry &= " And QRHdr.recApproveDt is null And QRHdr.Status in ('40','45','50','60','62','65') "
            ElseIf Val(arrParamString(31)) = 0 Then         ' Open
                strQry &= " And QRHdr.Status in ('00','10','30') "
            Else                                            ' Status
                strQry &= " And QRHdr.Status = '" & arrParamString(31) & "' "
            End If
        End If
        ' -- End - QR Status -------------------------------------

        ' -- PO Status -------------------------------------------
        If Val(arrParamString(26)) > 0 Then
            Select Case Val(arrParamString(26))
                Case 10                     ' 10 - Open
                    strQry &= " And ( Convert(int,PO.Status) = 0 And ISNULL(Hdr.Status,0) = 0 ) "
                Case 20                     ' 20 - Hold
                    strQry &= " And ( (Convert(int,PO.Status) = '20' And ISNULL(Hdr.Status,0) in (0,20) ) Or (Convert(int,PO.Status) in ('00','20') And ISNULL(Hdr.Status,0) = 20) ) "
                Case 50                     ' 50 - Cancelled
                    strQry &= " And ((Convert(int,PO.Status) = '50' And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50) "
                Case 65                     ' 65 - Closed
                    strQry &= " And ( (Convert(int,PO.Status) = '65' And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65) "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
        End If
        ' -- End - PO Status -------------------------------------

        ' -- Comments --------------------------------------------
        If Val(arrParamString(28)) > 0 Then     ' Have comments
            strQry &= " And (Select Count(pRowID) from Comment c1 " & _
                " Where c1.ContextType = '71' And c1.ContextID = QRHdr.pRowID "
            If Val(arrParamString(28)) = 1 Then     ' Unread Only
                strQry &= " And c1.pRowID not in " & _
                    " (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "           Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') "
            End If
            strQry &= " ) > 0 "
        End If
        ' -- End - Comments --------------------------------------

        ' -- PO Level --------------------------------------------
        If Trim(arrParamString(29)) <> "" Then
            strQry &= " And PO.POLevelID = '" & Trim(arrParamString(29)) & "' "
        End If
        ' -- End - PO Level --------------------------------------

        ' -- Color Code ------------------------------------------
        If Val(arrParamString(30)) > 0 Then
            strQry &= " And PO.ColorID = " & (Val(arrParamString(30)) - 1) & " "
        End If
        ' -- End - Color Code ------------------------------------

        ' -- PO QA Status ----------------------------------------
        If Trim(arrParamString(31)) <> "" Then strQry &= " and QRHdr.POQAStatusID = '" & Trim(arrParamString(31)) & "' "
        ' -- End - PO QA Status ----------------------------------

        ' -- Role ----------------------------------------
        Select Case Val(arrParamString(32))
            Case 1          ' Me As QR Team
                strQry &= " and QRHdr.QRID in (Select std.SubTeamHdrID From SubTeamDtl std " & _
                    " Where std.SubTeamHdrID = QRHdr.QRID And std.UserID = '" & Trim(arrParamString(31)) & "') "

            Case 2          ' Me As Inspector
                strQry &= " and sdQR.UserID = '" & Trim(UserID) & "' "

            Case Else       ' ALL
                ' DO Nothing
        End Select

        ' -- End - PO QA Status ----------------------------------

        '' -- Items in Inspection Report --------------------------
        'If Val(arrParamString(32)) > 0 Then
        '    strQry &= " And QRHdr.pRowID " & IIf(Val(arrParamString(32)) = 2, "not in", "in") & " " & _
        '        " (Select cQRDtl.QRHdrID from QRPOItemDtl cQRDtl " & _
        '        " Where cQRDtl.QRHdrID = QRHdr.pRowID ) "
        'End If
        '' -- End - Items -----------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Item ID
        If Trim(arrParamString(80)) <> "" Then strQry &= " And Dtl.ItemID = '" & Trim(arrParamString(80)) & "' "

        ' Customer
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.CustomerID", Trim(arrParamString(81)))

        ' Vendor; Location; Zone
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorID", Trim(arrParamString(82)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorAddress", Trim(arrParamString(83)))
        strQry &= FrontObject.GetMultiSelectionHelp("VenAddr.ZoneID", Trim(arrParamString(84)))

        ' Product Category
        strQry &= FrontObject.GetMultiSelectionHelp("gdC.pGenRowID", Trim(arrParamString(85)))

        ' Product 
        strQry &= FrontObject.GetMultiSelectionHelp("gdP.pGenRowID", Trim(arrParamString(86)))

        ' Team, MR, LR
        strQry &= FrontObject.GetMultiSelectionHelp("PO.TeamID", Trim(arrParamString(87)))
        strQry &= FrontObject.GetMultiSelectionHelp("PO.MRTeam", Trim(arrParamString(88)))
        strQry &= FrontObject.GetMultiSelectionHelp("PO.LRID", Trim(arrParamString(89)))

        ' QR, Inspection Level; 
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.QRID", Trim(arrParamString(90)))
        strQry &= FrontObject.GetMultiSelectionHelp("PO.QPAID", Trim(arrParamString(91)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectionLevel", Trim(arrParamString(92)))

        ' Type Of Inspection, Inspection Plan, Sampling Plan
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.TypeofInspection", Trim(arrParamString(93)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectionPlan", Trim(arrParamString(94)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.SamplingPlan", Trim(arrParamString(95)))

        ' QL Major; QL Minor
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.QLMajor", Trim(arrParamString(96)))
        strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.QLMInor", Trim(arrParamString(97)))

        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        ' Order By
        strQry &= "Order By QRHdr.InspectionDt, QRHdr.pRowID "
        '------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        QRInspectionListing120A = ds.Tables(0)
    End Function
#End Region

#Region " 220 - Generate - QR Calendar "
    Public Function QRInspectionCalendar220() As DataTable
        Dim strSql As String
        strReportName = "QR Calendar" : strSql = ""
        IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

        If Trim(arrParamString(25)) = "" Or Mid(arrParamString(25), 1, 3) = "045" Then        ' PO Activities
            If Val(arrParamString(26)) <> 10 Then
                strSql &= QRCalendarPlanned()
            End If
            If Val(arrParamString(26)) <= 10 Then
                strSql &= IIf(Trim(strSql) = "", "", " UNION ") & QRCalendarNotPlanned()
            End If
        End If

        If ContactType < 1 And (Trim(arrParamString(25)) = "" Or Mid(arrParamString(25), 1, 3) = "048") Then        ' Task to-do
            strSql &= IIf(Trim(strSql) = "", "", " UNION ") & QRCalendarTaskToDo()
        End If

        ' Order By
        strSql &= "Order By QR, Date_, _H_recType "
        '------------------------------------------------------------------
        ds = CommonFxn.GetData(strSql)
        QRInspectionCalendar220 = ds.Tables(0)
    End Function
    Private Function QRCalendarNotPlanned() As String
        Dim strSql, strValue As String
        strValue = ""

        strSql = " Select 1 As _H_recType, Dtl.pRowID As _H_pRowID, POTnA.EstimatedDt As Day_,  " & _
            " POTnA.EstimatedDt As Date_, POTnA.EstimatedDt As Target_Date_, " & _
            " ISNULL(shQR.UserName,'') as QR, ISNULL(shQR.UserName,'') As Inspector, ISNULL(gdZone.MainDescr,'') As Zone_, " & _
            " ISNULL(VenAddr.DisplayName,'') as Vendor_Address, ISNULL(Ven.DisplayName,'') as Vendor, " & _
            " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(gdDept.MainDescr,'') As Department, " & _
            " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As Buyer_PO_No, " & _
            " ISNULL(PO.FileNumber,'') AS FileNumber, ISNULL(PO.IIPONo,'') As Temporary_PO_No, PO.pRowID As PO_ID, " & _
            " ISNULL(gActivity.MainDescr,'') As Activity,  ISNULL(Hdr.CustomerItemRef,'') As Customer_Item_Reference, " & _
            " ISNULL(Hdr.CustomerItemRef2,'') As Customer_Article_No, " & _
            " ISNULL(Hdr.VendorItemRef,'') As Vendor_Item_Reference,  ISNULL(DtlItm.ItemNo,'') As Item_No, ISNULL(gdColor.MainDescr,'') As Color_, " & _
            " 'Not Planned' As Activity_Status,  Space(10) As Car_Required, " & _
            " ISNULL(Hdr.HotStatus,0) As _IMG_HotStatus, ISNULL(Hdr.pRowID,'') As _H_IMG_HotStatus, " & _
            " " & _
            " Status = (Case " & _
            "           When (CONVERT(int,PO.Status) = 50 And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50 Then 'Cancel' " & _
            "           When (CONVERT(int,PO.Status) = 65 And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65 Then 'Close' " & _
            "           When (CONVERT(int,PO.Status) = 20 And ISNULL(Hdr.Status,0) in (0,20) ) Or (CONVERT(int,PO.Status) in (0,20,70) And ISNULL(Hdr.Status,0) = 20) Then 'On Hold' " & _
            "           When (CONVERT(int,PO.Status) = 0 And " & IIf(IsPOApprovalEnabled, "1", "0") & " > 0) Then 'On Hold' " & _
            "           Else 'In-progress' " & _
            "       End), " & _
            " _H_Status = dbo.fnPOItemStatus(PO.Status, Hdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
            " " & _
            " Order_Type = (Case PO.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(GenPrjName.MainDescr,'') as Project_Name, ISNULL(gdPOCategory.MainDescr,'') As PO_Category, " & _
            " ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt) As Latest_Delivery_Date, " & _
            " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)) As ETD, " & _
            " Space(10) As Time_Spent_In_hrs, Space(10) As Total_Time_Spent_In_hrs, " & _
            " ISNULL(PO.VendorID,'') As _H_VendorID, ISNULL(PO.CustomerID,'') As _H_CustomerID, " & _
            " ISNULL(PO.CompanyID,'') As _H_CompanyID, ISNULL(PO.POType,'') As _H_POType, " & _
            " ISNULL(PO.QRID,'') As _H_QRID, PO.pRowID As _H_POID, ISNULL(POTnA.ActivityID,'') As _H_ActivityID, " & _
            " Hdr.ExFactory As ExFactory_Date, Hdr.DeliveryDt As Delivery_Date, Hdr.ConfirmDelDt As Conf_Delivery_Date, " & _
            " ISNULL(gdC.MainDescr,'') As Product_Category, ISNULL(gdSC.MainDescr,'') As Product_Sub_Category, ISNULL(gdP.MainDescr,'') As Product_, " & _
            " Null As Modified_On, Space(10) As Modified_By, " & _
            " Color_Code = (Case PO.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End), " & _
            " '' as PO_QA_Status, '' as Reason_for_Status_Change, Null As Approved_on, '' as Approved_by, " & _
            " " & _
            " POStat.NoOfSKU As Number_of_Items, POStat.Amount As Purchase_Order_Value, " & _
            " Purchase_Order_CBM = (Case When ISNULL(PO.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(PO.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Weight = (Case When ISNULL(PO.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(PO.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(PO.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " (ISNULL(Hdr.Price,0)*ISNULL(Hdr.Qty,0)) As Purchase_Order_Item_Value, " & _
            " Purchase_Order_Item_CBM = (Case When ISNULL(Hdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Item_Weight = (Case When ISNULL(Hdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(Hdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " Remarks = ISNULL((Select Cast(a.Description as Varchar(2000)) As Comments " & _
            "                   From Comment a " & _
            "                   Where a.ContextType = '52' And a.ContextID = Hdr.pRowID " & _
            "                   And a.recUser In (Select UserID From UserTeams Where UserType = '03') " & _
            "                   And a.pRowID = (Select Max(b.pRowID) As pRowID From Comment b " & _
            "                                   Where b.ContextType = '52' And b.ContextID = Hdr.pRowID " & _
            "                                   And b.recUser In (Select UserID From UserTeams Where UserType = '03'))),''), " & _
            " '' as  InspectionReportNo, " & _
            " " & FrontObject.ActivityRulesNPolicies(BuyerEaseBH.FrontCommon.InspectionRules.InspectionVersion, BuyerEaseBH.FrontCommon.InspectionActivityGroup.Final) & " As InspectionVersion, " & _
            " " & FrontObject.ActivityRulesNPolicies(BuyerEaseBH.FrontCommon.InspectionRules.InspectionMode, BuyerEaseBH.FrontCommon.InspectionActivityGroup.Final) & " As InspectionMode " & _
            " From POHdr PO " & _
            " Inner Join POItemHdr Hdr on Hdr.POID = PO.pRowID " & _
            " Inner Join POItemDtl Dtl on Dtl.POItemHdrID = Hdr.pRowID " & _
            " Inner Join POStat on POStat.POID = PO.pRowID " & _
            " Inner Join GenMst gActivity On gActivity.GenID = '045' And gActivity.LocID='SYS' " & _
            " Inner Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = gActivity.pGenRowID " & _
            " Inner Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = PO.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = PO.VendorID " & _
            " Left Join AssoAddress VenAddr On VenAddr.AddrType = '01' And VenAddr.AssoID = PO.VendorID And VenAddr.AssoMainID = '02' " & _
            " Left Join GenMst gdZone On gdZone.pGenRowID = VenAddr.ZoneID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = PO.DeptID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
            " Left Join SubTeamHeader shQR on shQR.pRowID = PO.QRID " & _
            " Left Join GenMst gdP on gdP.pGenRowID = DtlItm.ProdID  Left Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
            " Left Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
            " Left join GenMst gdColor On gdColor.pGenRowID = Dtl.ColorID And gdColor.GenID = '010' " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = PO.POLevelID " & _
            " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = PO.ProjectName " & _
            " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID = PO.POCatgID " & _
            " Where (Convert(int,PO.Status) < 50 Or Convert(int,PO.Status) = 70) And Hdr.Status < 50 And POTnA.ActualDt is null " & _
            "   And Dtl.OrderQty > ISNULL((Select Sum(Case " & _
            "                   When CONVERT(int,AnyQRHdr.Status) in (0,10,30) Then AnyQRPO.OrderQty " & _
            "                   When CONVERT(int,AnyQRHdr.Status) in (40,45,50) Then AnyQRItem.AcceptedQty " & _
            "                   Else AnyQRItem.AvailableQty " & _
            "               End) " & _
            "           From QRPOItemDtl AnyQRItem " & _
            "           Inner Join QRFeedbackHdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItem.QRHdrID " & _
            "               And AnyQRHdr.ActivityID = POTnA.ActivityID " & _
            "               And CONVERT(int,AnyQRHdr.Status) in (0,10,30,40,45,50) " & _
            "           Inner Join POItemDtl AnyQRPO on AnyQRPO.pRowID = AnyQRItem.POItemDtlRowID " & _
            "           Where AnyQRItem.POItemDtlRowID = Dtl.pRowID),0) "

        ' -- Role - Inspector ------------------------------------
        If Val(arrParamString(32)) = 10 Then        ' QR Head only
            strSql &= " And PO.QRID in (Select sQR.pRowID From SubTeamHdr sQR " & _
                " Where sQR.pRowID = PO.QRID And sQR.UserType = '03' And sQR.HeadUserID = '" & UserID & "') "
        Else            ' Anyone
            strSql &= " And " & POFxn.GetUserInPOTeamCount(, "PO", ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "
        End If
        ' -- End - Role - Inspector ------------------------------

        ' -- Quick Search ----------------------------------------
        If Trim(arrParamString(48)) <> "" Then
            strValue = Trim(arrParamString(48))
            strSql &= " And ( ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(VenAddr.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(VenAddr.Address,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(gActivity.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(DtlItm.ItemDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(DtlItm.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.ItemSet,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemRef,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemRef2,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.VendorItemRef,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.UPCNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.BuyerPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.IIPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.pRowID,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.pRowID,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdColor.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
        End If
        ' --------------------------------------------------------

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        strSql &= " And POTnA.EstimatedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, POTnA.EstimatedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        ' -- End - Period ----------------------------------------

        ' -- Activity --------------------------------------------
        If Trim(Mid(arrParamString(25), 5, 10)) <> "" Then strSql &= " and POTnA.ActivityID = '" & Trim(Mid(arrParamString(25), 5, 10)) & "' "
        ' -- End - Activity --------------------------------------

        ' -- QR Status -------------------------------------------
        Select Case Val(arrParamString(26))
            Case 10             ' Not Planned
            Case Else
                ' DO Nothing
        End Select
        ' -- End - QR Status -------------------------------------

        ' -- PO Status -------------------------------------------
        Select Case Val(arrParamString(27))
            Case 8                     ' 8 - Open
                strSql &= " And (Convert(int,PO.Status) = " & IIf(IsPOApprovalEnabled, 70, 0) & " AND Hdr.Status = 0) "
            Case 20                     ' 20 - Hold
                strSql &= " And ( (Convert(int,PO.Status) in (20" & IIf(IsPOApprovalEnabled, ",0", "") & ") And ISNULL(Hdr.Status,0) in (0,20) ) Or (Convert(int,PO.Status) in (0,20,70) And ISNULL(Hdr.Status,0) = 20) ) "
            Case 10                     ' 10 - Pending for Approval
                strSql &= " And (Convert(int,PO.Status) in (0) AND Hdr.Status <= 20) "
            Case 70                     ' 70 - Approved
                strSql &= " And (Convert(int,PO.Status) in (70) AND Hdr.Status <= 20) "
            Case 50                     ' 50 - Cancelled
                strSql &= " And ((PO.Status = '50' And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50) "
            Case 65                     ' 65 - Closed
                strSql &= " And ( (PO.Status = '65' And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - PO Status -------------------------------------

        ' -- Order Type ------------------------------------------
        If Val(arrParamString(28)) > 0 Then strSql &= " and PO.OrderType = " & (Val(arrParamString(28)) - 1) & " "
        ' -- End - Order Type ------------------------------------

        ' -- PO Level --------------------------------------------
        If Trim(arrParamString(29)) <> "" Then
            strSql &= " And PO.POLevelID = '" & Trim(arrParamString(29)) & "' "
        End If
        ' -- End - PO Level --------------------------------------

        ' -- Color Code ------------------------------------------
        If Val(arrParamString(30)) > 0 Then
            strSql &= " And PO.ColorID = " & (Val(arrParamString(30)) - 1) & " "
        End If
        ' -- End - Color Code ------------------------------------


        ' -- Selection Criteria ----------------------------------
        ' Customer
        strSql &= FrontObject.GetMultiSelectionHelp("PO.CustomerID", Trim(arrParamString(81)))

        ' Vendor; Location; Zone
        strSql &= FrontObject.GetMultiSelectionHelp("PO.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("VenAddr.pRowID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("VenAddr.ZoneID", Trim(arrParamString(84)))

        ' Product Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdC.pGenRowID", Trim(arrParamString(85)))
        'If Trim(arrParamString(85)) <> "" Then strSql &= " And  " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")

        ' Product Sub Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", Trim(arrParamString(86)))

        ' Product 
        strSql &= FrontObject.GetMultiSelectionHelp("gdP.pGenRowID", Trim(arrParamString(87)))

        ' Team, QR
        strSql &= FrontObject.GetMultiSelectionHelp("PO.TeamID", Trim(arrParamString(88)))
        strSql &= FrontObject.GetMultiSelectionHelp("PO.QRID", Trim(arrParamString(89)))

        ' Dept
        strSql &= FrontObject.GetMultiSelectionHelp("PO.DeptID", Trim(arrParamString(94)))

        ' Project Name
        strSql &= FrontObject.GetMultiSelectionHelp("PO.ProjectName", Trim(arrParamString(95)))
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        Return strSql
    End Function
    Private Function QRCalendarPlanned() As String
        Dim strSql, strValue As String
        strSql = " Select 0 As _H_recType, QRHdr.pRowID as _H_pRowID, QRHdr.InspectionDt as Day_, QRHdr.InspectionDt as Date_, " & _
            " POTnA.EstimatedDt As Target_Date_, " & _
            " ISNULL(shQR.UserName,'') As QR, ISNULL(sdQR.UserName,'') as Inspector, " & _
            " ISNULL(gdZone.MainDescr,'') As Zone_,  ISNULL(VenAddr.DisplayName,'') as Vendor_Address, ISNULL(Ven.DisplayName,'') as Vendor, " & _
            " ISNULL(Cust.DisplayName,'') as Customer, " & _
            " ISNULL(gdDept.MainDescr,'') As Department, " & _
            " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As Buyer_PO_No, " & _
            " ISNULL(PO.FileNumber,'') AS FileNumber, ISNULL(PO.IIPONo,'') As Temporary_PO_No, PO.pRowID As PO_ID, " & _
            " ISNULL(gActivity.MainDescr,'') As Activity, " & _
            " ISNULL(Hdr.CustomerItemRef,'') As Customer_Item_Reference, " & _
            " ISNULL(Hdr.CustomerItemRef2,'') As Customer_Article_No, " & _
            " ISNULL(Hdr.VendorItemRef,'') As Vendor_Item_Reference, " & _
            " ISNULL(DtlItm.ItemNo,'') As Item_No, ISNULL(gdColor.MainDescr,'') As Color_, " & _
            " ISNULL(sysStatus.MainDescr,'') As Activity_Status, Space(10) As Car_Required, " & _
            " ISNULL(Hdr.HotStatus,0) As _IMG_HotStatus, ISNULL(Hdr.pRowID,'') As _H_IMG_HotStatus, " & _
            " " & _
            " Status = (Case " & _
            "           When (CONVERT(int,PO.Status) = 50 And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50 Then 'Cancel' " & _
            "           When (CONVERT(int,PO.Status) = 65 And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65 Then 'Close' " & _
            "           When (CONVERT(int,PO.Status) = 20 And ISNULL(Hdr.Status,0) in (0,20) ) Or (CONVERT(int,PO.Status) in (0,20,70) And ISNULL(Hdr.Status,0) = 20) Then 'On Hold' " & _
            "           When (CONVERT(int,PO.Status) = 0 And " & IIf(IsPOApprovalEnabled, "1", "0") & " > 0) Then 'On Hold' " & _
            "           Else 'In-progress' " & _
            "       End), " & _
            " _H_Status = dbo.fnPOItemStatus(PO.Status, Hdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
            " " & _
            " Order_Type = (Case PO.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(GenPrjName.MainDescr,'') as Project_Name, ISNULL(gdPOCategory.MainDescr,'') As PO_Category , " & _
            " ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt) As Latest_Delivery_Date, " & _
            " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)) As ETD, " & _
            " /*Space(10) As Time_Spent_In_hrs, Space(10) As Total_Time_Spent_In_hrs,*/ " & _
            " CONVERT(varchar,datediff(Minute,QRHdr.InspstartTime,QRHdr.CompleteTime)/60)+':'+CONVERT(varchar,datediff(Minute,QRHdr.InspstartTime,QRHdr.CompleteTime)%60)As Time_Spent_In_hrs, " & _
            " CONVERT(varchar,datediff(Minute,QRHdr.ArrivalTime,QRHdr.CompleteTime)/60)+':'+CONVERT(varchar,datediff(Minute,QRHdr.ArrivalTime,QRHdr.CompleteTime)%60)As Total_Time_Spent_In_hrs, " & _
            " ISNULL(QRHdr.VendorID,'') As _H_VendorID, ISNULL(QRHdr.CustomerID,'') As _H_CustomerID, " & _
            " ISNULL(QRHdr.CompanyID,'') As _H_CompanyID, ISNULL(QRHdr.POType,'') As _H_POType, " & _
            " ISNULL(QRHdr.QRID,'') As _H_QRID, PO.pRowID As _H_POID, ISNULL(QRHdr.ActivityID,'') As _H_ActivityID, " & _
            " Hdr.ExFactory As ExFactory_Date, Hdr.DeliveryDt As Delivery_Date, Hdr.ConfirmDelDt As Conf_Delivery_Date, " & _
            " ISNULL(gdC.MainDescr,'') As Product_Category, ISNULL(gdSC.MainDescr,'') As Product_Sub_Category, ISNULL(gdP.MainDescr,'') As Product_, " & _
            " QRHdr.recDt As Modified_On, ISNULL(um.UserName,'') As Modified_By, " & _
            " Color_Code = (Case PO.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End), " & _
            " ISNULL(gdPOQAStatus.MainDescr,'[Not Selected]') As PO_QA_Status ," & _
            " Reason_for_Status_Change = Case When QRHdr.POQAStatusChangeID is not null Then ISNULL(gdStatusReasonChange.Maindescr,'') " & _
            "                   else QRHdr.POQAStatusChangeDescr End, " & _
            " QRHdr.recApproveDt As Approved_on,  " & _
            " Approved_by = (Case When QRHdr.recApproveDt is not null Then ISNULL(UMA.UserName,'') " & _
            "           When QRHdr.recApproveDt is null And QRHdr.Status in ('40','45','50','60','62','65') Then 'Pending'" & _
            "           Else '' End), " & _
            " " & _
            " POStat.NoOfSKU As Number_of_Items, POStat.Amount As Purchase_Order_Value, " & _
            " Purchase_Order_CBM = (Case When ISNULL(PO.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(PO.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Weight = (Case When ISNULL(PO.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(PO.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(PO.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " (ISNULL(Hdr.Price,0)*ISNULL(Hdr.Qty,0)) As Purchase_Order_Item_Value, " & _
            " Purchase_Order_Item_CBM = (Case When ISNULL(Hdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Item_Weight = (Case When ISNULL(Hdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(Hdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(Hdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " Remarks = ISNULL((Select Cast(a.Description as Varchar(2000)) As Comments " & _
            "               From Comment a " & _
            "               Where a.ContextType = '71' And a.ContextID = QRHdr.pRowID " & _
            "               And a.recUser In (Select UserID From UserTeams Where UserType = '03') " & _
            "               And a.pRowID = (Select Max(b.pRowID) As pRowID From Comment b " & _
            "                               Where b.ContextType = '71' And b.ContextID = QRHdr.pRowID " & _
            "                               And b.recUser In (Select UserID From UserTeams Where UserType = '03'))),''), " & _
            " QRHdr.pRowID as InspectionReportNo," & _
            " ISNULL(QRHdr.InspectionVersion,0) As InspectionVersion, ISNULL(QRHdr.InspectionMode,0) As InspectionMode " & _
            " From QRFeedbackhdr QRHdr " & _
            " Inner Join QRPOItemDtl QRItem on QRItem.QRHdrID = QRHdr.pRowID " & _
            " Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
            " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.POItemhdrID " & _
            " Inner Join POHdr PO on PO.pRowID = Hdr.POID " & _
            " Inner Join POStat on POStat.POID = PO.pRowID " & _
            " Inner Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID /* POTnA.pRowID = QRItem.POTnARowID */ " & _
            " Inner Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
            " Left Join GenMst gdColor On gdColor.pGenRowID = Dtl.ColorID " & _
            " Left Join GenMst gdP on gdP.pGenRowID = DtlItm.ProdID " & _
            " Left Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
            " Left Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = PO.DeptID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
            " Left Join AssoAddress VenAddr On VenAddr.pRowID = QRHdr.VendorAddress and VenAddr.AssoMainID='02' " & _
            " Left Join GenMst gdZone On gdZone.pGenRowID = VenAddr.ZoneID " & _
            " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
            " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
            " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityID " & _
            " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
            " Left Join UserMaster um On um.pUserID = QRHdr.recUser " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = PO.POLevelID " & _
            " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = PO.ProjectName " & _
            " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID = PO.POCatgID " & _
            " Left Join GenMst gdPOQAStatus On gdPOQAStatus.GenID='360' And gdPOQAStatus.pGEnRowID = QRHdr.POQAStatusID " & _
            " Left Join GenMst gdStatusReasonChange On gdStatusReasonChange.GenID='365' And gdStatusReasonChange.pGenRowID = QRHdr.POQAStatusChangeID " & _
            " Left Join UserMaster UMA on UMA.pUserID = QRHdr.RecApproveUser " & _
            " Where 1=1 "

        strSql &= " And ISNULL(QRHdr.ArrivalTime,'00:00') like '[0-2][0-9]:[0-5][0-9]'" & _
            " And ISNULL(QRHdr.InspstartTime,'00:00') like '[0-2][0-9]:[0-5][0-9]'" & _
            " And ISNULL(QRHdr.CompleteTime,'00:00') like '[0-2][0-9]:[0-5][0-9]'"

        strSql &= " And " & POFxn.GetUserInPOTeamCount(, "PO", ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "

        ' -- Quick Search ----------------------------------------
        If Trim(arrParamString(48)) <> "" Then
            strValue = Trim(arrParamString(48))
            strSql &= " And ( ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(VenAddr.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(VenAddr.Address,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(VenAddr.City,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(VenAddr.State,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(sdQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(DtlItm.ItemDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(DtlItm.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.ItemSet,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemRef,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemRef2,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.VendorItemRef,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CustomerItemDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.UPCNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.BuyerPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.IIPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.pRowID,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(PO.pRowID,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdColor.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
        End If
        ' --------------------------------------------------------

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        strSql &= " And QRHdr.InspectionDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, QRHdr.InspectionDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        ' -- End - Period ----------------------------------------

        ' -- Activity --------------------------------------------
        If Trim(Mid(arrParamString(25), 5, 10)) <> "" Then strSql &= " and QRHdr.ActivityID = '" & Trim(Mid(arrParamString(25), 5, 10)) & "' "
        ' -- End - Activity --------------------------------------

        ' -- QR Status -------------------------------------------
        ' All~|Not Planned~10|Planned~20|Inspected~30|Aborted~40
        Select Case Val(arrParamString(26))
            Case 20             ' Planned
                strSql &= " And CONVERT(int,QRHdr.Status) in (0,10,30) "
            Case 30             ' Inspected
                strSql &= " And CONVERT(int,QRHdr.Status) in (40,45,50,60,62,65) "
            Case 40             ' Aborted
                strSql &= " And CONVERT(int,QRHdr.Status) in (20) "
            Case 50             ' Accepted
                strSql &= " And CONVERT(int,QRHdr.Status) in (40,45,50) "
            Case 60             ' Rejected
                strSql &= " And CONVERT(int,QRHdr.Status) in (60,62,65) "
            Case Else
                ' DO Nothing
        End Select
        ' -- End - QR Status -------------------------------------

        ' -- PO Status -------------------------------------------
        Select Case Val(arrParamString(27))
            Case 8                     ' 8 - Open
                strSql &= " And (Convert(int,PO.Status) = " & IIf(IsPOApprovalEnabled, 70, 0) & " AND Hdr.Status = 0) "
            Case 20                     ' 20 - Hold
                strSql &= " And ( (Convert(int,PO.Status) in (20" & IIf(IsPOApprovalEnabled, ",0", "") & ") And ISNULL(Hdr.Status,0) in (0,20) ) Or (Convert(int,PO.Status) in (0,20,70) And ISNULL(Hdr.Status,0) = 20) ) "
            Case 10                     ' 10 - Pending for Approval
                strSql &= " And (Convert(int,PO.Status) in (0) AND Hdr.Status <= 20) "
            Case 70                     ' 70 - Approved
                strSql &= " And (Convert(int,PO.Status) in (70) AND Hdr.Status <= 20) "
            Case 50                     ' 50 - Cancelled
                strSql &= " And ((PO.Status = '50' And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50) "
            Case 65                     ' 65 - Closed
                strSql &= " And ( (PO.Status = '65' And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - PO Status -------------------------------------

        ' -- Order Type ------------------------------------------
        If Val(arrParamString(28)) > 0 Then strSql &= " and PO.OrderType = " & (Val(arrParamString(28)) - 1) & " "
        ' -- End - Order Type ------------------------------------

        ' -- PO Level --------------------------------------------
        If Trim(arrParamString(29)) <> "" Then
            strSql &= " And PO.POLevelID = '" & Trim(arrParamString(29)) & "' "
        End If
        ' -- End - PO Level --------------------------------------

        ' -- Color Code ------------------------------------------
        If Val(arrParamString(30)) > 0 Then
            strSql &= " And PO.ColorID = " & (Val(arrParamString(30)) - 1) & " "
        End If
        ' -- End - Color Code ------------------------------------

        ' -- PO QA Status ----------------------------------------
        If Trim(arrParamString(31)) <> "" Then strSql &= " and QRHdr.POQAStatusID='" & Trim(arrParamString(31)) & "'"
        ' -- End - PO QA Status ----------------------------------

        ' -- Role - Inspector ------------------------------------
        If Val(arrParamString(32)) = 10 Then        ' QR Head only
            strSql &= " And QRHdr.QRID in (Select sQR.pRowID From SubTeamHdr sQR " & _
                " Where sQR.pRowID = QRHdr.QRID And sQR.UserType = '03' And sQR.HeadUserID = '" & UserID & "') "
        ElseIf Val(arrParamString(32)) = 20 Then        ' Allocated Inspector
            strSql &= " And QRHdr.InspectorID = '" & UserID & "' "
        End If
        ' -- End - Role - Inspector ------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Customer
        strSql &= FrontObject.GetMultiSelectionHelp("QRHdr.CustomerID", Trim(arrParamString(81)))

        ' Vendor; Location; Zone
        strSql &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorAddress", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("QRHdr.ZoneID", Trim(arrParamString(84)))

        ' Product Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdC.pGenRowID", Trim(arrParamString(85)))

        ' Product Sub Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", Trim(arrParamString(86)))

        ' Product 
        strSql &= FrontObject.GetMultiSelectionHelp("gdP.pGenRowID", Trim(arrParamString(87)))

        ' Team, QR, Inspector
        strSql &= FrontObject.GetMultiSelectionHelp("PO.TeamID", Trim(arrParamString(88)))
        strSql &= FrontObject.GetMultiSelectionHelp("QRHdr.QRID", Trim(arrParamString(89)))
        strSql &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectorID", Trim(arrParamString(90)))

        ' Inspection Level; QL Major; QL Minor
        strSql &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectionLevel", Trim(arrParamString(91)))
        strSql &= FrontObject.GetMultiSelectionHelp("QRHdr.QLMajor", Trim(arrParamString(92)))
        strSql &= FrontObject.GetMultiSelectionHelp("QRHdr.QLMinor", Trim(arrParamString(93)))

        ' Dept
        strSql &= FrontObject.GetMultiSelectionHelp("PO.DeptID", Trim(arrParamString(94)))

        ' Project Name
        strSql &= FrontObject.GetMultiSelectionHelp("PO.ProjectName", Trim(arrParamString(95)))
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        Return strSql
    End Function
    Private Function QRCalendarTaskToDo() As String
        Dim strSql, strValue As String

        strValue = ""
        strSql = " Select (Case When Dtl.TaskID is not Null Then 3 Else 2 End) As _H_recType, Dtl.pRowID As _H_pRowID, Dtl.DueDate As Day_,  Dtl.DueDate As Date_, Dtl.DueDate As Target_Date_, " & _
            " ISNULL(us.UserName,'') as QR, ISNULL(us.UserName,'') As Inspector, Space(10) As Zone_, " & _
            " Space(10) as Vendor_Address, Space(10) as Vendor, " & _
            " Space(10) as Customer, Space(10) As Department, " & _
            " Space(10) As Buyer_PO_No, Space(10) As FileNumber, Space(10) As Temporary_PO_No, Space(10) As PO_ID, " & _
            " (Case When Dtl.TaskID is not Null Then ISNULL(gdTask.MainDescr,'') Else ISNULL(gActivity.MainDescr,'') End)  As Activity, Dtl.TaskTitle As Customer_Item_Reference, Space(10) As Customer_Article_No, " & _
            " Space(10) As Vendor_Item_Reference, Space(10) As Item_No, Space(10) As Color_, " & _
            " Activity_Status = (Case When Dtl.recEnable = 0 Then 'Cancelled' " & _
            "                 When Dtl.recEnable = 1 And Dtl.CompleteDt is not Null Then 'Completed' " & _
            "                 When Dtl.recEnable = 1 And Dtl.CompleteDt is Null And DateDiff(day, Dtl.DueDate, getdate()) > 0 Then 'Overdue' " & _
            "                 Else 'Pending' " & _
            "           End)," & _
            " Space(10) As Car_Required, 0 As _IMG_HotStatus, Space(10) As _H_IMG_HotStatus, " & _
            " Space(10) As Status, 0 As _H_Status, Space(10) As Order_Type, " & _
            " Space(100) As PO_Level, Space(100) As Project_Name, Space(100) As PO_Category," & _
            " Convert(datetime,null) As Latest_Delivery_Date, Convert(datetime,null) As ETD, " & _
            " Space(10) As Time_Spent_In_hrs, Space(10) As Total_Time_Spent_In_hrs, " & _
            " Space(10) As _H_VendorID, Space(10) As _H_CustomerID, Space(10) As _H_CompanyID, Space(2) As _H_POType, " & _
            " ISNULL(Dtl.UserID,'') As _H_QRID, '' As _H_POID, ISNULL(Dtl.CatgID,'') As _H_ActivityID, " & _
            " Null As ExFactory_Date, Null As Delivery_Date, Null As Conf_Delivery_Date, " & _
            " '' As Product_Category, '' As Product_Sub_Category, '' As Product_, " & _
            " Null As Modified_On, Space(10) As Modified_By, " & _
            " Space(10) As Color_Code, " & _
            " '' as PO_QA_Status, '' as Reason_for_Status_Change, Null As Approved_on, '' as Approved_by, " & _
            " " & _
            " 0 As Number_of_Items, 0 As Purchase_Order_Value, '' As Purchase_Order_CBM, '' As Purchase_Order_Weight, " & _
            " 0 As Purchase_Order_Item_Value, '' As Purchase_Order_Item_CBM, '' As Purchase_Order_Item_Weight, " & _
            " " & _
            " ISNULL(Dtl.TaskDescr,'') As Remarks,'' as InspectionReportNo, " & _
            " " & FrontObject.ActivityRulesNPolicies(BuyerEaseBH.FrontCommon.InspectionRules.InspectionVersion, BuyerEaseBH.FrontCommon.InspectionActivityGroup.Final) & " As InspectionVersion, " & _
            " " & FrontObject.ActivityRulesNPolicies(BuyerEaseBH.FrontCommon.InspectionRules.InspectionMode, BuyerEaseBH.FrontCommon.InspectionActivityGroup.Final) & " As InspectionMode " & _
            " From UserTaskDtl Dtl " & _
            " Inner Join GenMst gActivity On gActivity.GenID = '048' And gActivity.pGenRowID = Dtl.CatgID " & _
            " Left Join GenMst gdTask On gdTask.GenID = '045' And gdTask.pGenRowID = Dtl.TaskID " & _
            " Left join UserMaster us On us.pUserID = Dtl.UserID " & _
            " Where 1=1 "

        ' ---- Check of Self Or Team ----------------------------------
        strSql &= " And gActivity.numVal1 = 1 And Dtl.UserID in (" & GetUsersInTeam(UserID) & ") "
        'strQry &= " And ( " & _
        '    "               (gActivity.numVal1 = 0 And Dtl.UserID = '" & UserID & "') " & _
        '    "           Or " & _
        '    "               (gActivity.numVal1 = 1 And Dtl.UserID in (" & GetUsersInTeam(UserID) & ") ) " & _
        '    " ) "
        ' -------------------------------------------------------------

        ' -- Quick Search ----------------------------------------
        If Trim(arrParamString(48)) <> "" Then
            strValue = Trim(arrParamString(48))
            strSql &= " And ( ISNULL(gActivity.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Dtl.TaskTitle,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Dtl.TaskDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(us.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    "   ) "
        End If
        ' --------------------------------------------------------

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        strSql &= " And Dtl.DueDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, Dtl.DueDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        ' -- End - Period ----------------------------------------

        ' -- Activity --------------------------------------------
        If Trim(Mid(arrParamString(25), 5, 10)) <> "" Then strSql &= " And Dtl.CatgID = '" & Trim(Mid(arrParamString(25), 5, 10)) & "' "
        ' -- End - Activity --------------------------------------

        ' -- QR Status -------------------------------------------
        ' All~|Not Planned~10|Planned~20|Inspected~30|Aborted~40
        Select Case Val(arrParamString(26))
            Case 20             ' Planned / Pending
                strSql &= " And Dtl.recEnable = 1 And Dtl.CompleteDt is null "
            Case 30             ' Inspected / Completed
                strSql &= " And Dtl.recEnable = 1 And Dtl.CompleteDt is not null "
            Case 40             ' Aborted / Cancelled
                strSql &= " And Dtl.recEnable = 0 "
            Case Else
                ' DO Nothing
        End Select
        ' -- End - QR Status -------------------------------------

        ' -- Selection Criteria ----------------------------------
        '       NONE
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        Return strSql
    End Function
#End Region

#Region " 109 - Generate - Quality Level Listing "
    Public Function QualityLevelListing() As DataTable
        Dim intColLoop, intRowLoop As Integer
        Dim strQry As String
        Dim dt As DataTable
        Dim dRow(), nRow As DataRow

        strReportName = "Quality Level Listing"

        ' == Load Data ===========================================================================================
        ' -- Load Quality Level --------------------------------
        strQry = " Select pRowID As QLID, QualityLevel As QLDescr " & _
            " From QualityLevel Where recEnable=1 Order by QLDescr "
        ds = CommonFxn.GetData(strQry)
        dt = ds.Tables(0)
        ' ------------------------------------------------------

        ' -- Build Data Table ----------------------------------------------------------
        strQry = "Select Space(10) As Sample_Size_Code, Space(10) As Sample_Size "
        For intColLoop = 0 To dt.Rows.Count - 1
            strQry &= ", Space(10) As '" & Replace(dt.Rows(intColLoop).Item("QLDescr"), "'", "''") & "' "
        Next
        strQry &= " Where 1=2 "
        ' -- Load Sample Sizes ---------------------------------
        strQry &= "                 " & Chr(253) & "                " & _
            " Select pGenRowID As SampleSizeID, MainDescr As SampleSizeDescr, numVal1 As SampleSizeQty " & _
            " From GenMst Where GenID = '320' Order by MainDescr "
        ' ------------------------------------------------------
        ' -- Load Quality Level Details ------------------------
        strQry &= "                 " & Chr(253) & "                " & _
            " Select SampleCode, QLHdrID, Accepted From QualityLevelDtl "
        ' ------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        If dt.Rows.Count < 1 Then Return ds.Tables(0)
        ' ========================================================================================================

        ' == Populate Data =======================================================================================
        For intRowLoop = 0 To ds.Tables(1).Rows.Count - 1
            nRow = ds.Tables(0).NewRow()
            nRow("Sample_Size_Code") = ds.Tables(1).Rows(intRowLoop).Item("SampleSizeDescr")
            nRow("Sample_Size") = Replace(Right(Space(10) & Format(ds.Tables(1).Rows(intRowLoop).Item("SampleSizeQty"), "##,###"), 10), " ", "&nbsp;")

            For intColLoop = 0 To dt.Rows.Count - 1
                dRow = ds.Tables(2).Select("SampleCode = '" & ds.Tables(1).Rows(intRowLoop).Item("SampleSizeID") & "' " & _
                    " And QLHdrID = '" & dt.Rows(intColLoop).Item("QLID") & "'")
                If dRow.Length > 0 Then
                    'nRow("'" & Replace(dt.Rows(intColLoop).Item("QLDescr"), "'", "''") & "'") = dRow(0).Item("Accepted")
                    nRow(intColLoop + 2) = Replace(Right(Space(10) & Format(dRow(0).Item("Accepted"), "##,###;(##,###)"), 10), " ", "&nbsp;")
                Else
                    nRow(intColLoop + 2) = Replace(Space(9), " ", "&nbsp;") & "|"
                End If
            Next

            ds.Tables(0).Rows.Add(nRow)
        Next
        ' ========================================================================================================
        QualityLevelListing = ds.Tables(0)
    End Function
#End Region

#Region " 108 - Generate - Inspection Level Listing "
    Public Function InspectionLevelListing() As DataTable
        Dim intColLoop, intRowLoop As Integer
        Dim strQry, strValue As String
        Dim dt As DataTable
        Dim dRow(), nRow As DataRow

        strReportName = "Inspection Level Listing"

        ' == Load Data ===========================================================================================
        ' -- Load Quality Level --------------------------------
        strQry = " Select pRowID As ILID, pRowID, InspDescr As ILDescr, InspAbbrv As ILAbbrv " & _
            " From InsplvlHdr Where recEnable=1 Order by ILID "
        ds = CommonFxn.GetData(strQry)
        dt = ds.Tables(0)
        ' ------------------------------------------------------

        ' -- Build Data Table ----------------------------------------------------------
        strQry = "Select Space(100) As Batch_Size "
        For intColLoop = 0 To dt.Rows.Count - 1
            strQry &= ", Space(10) As '" & Replace(Trim(dt.Rows(intColLoop).Item("ILAbbrv")), "'", "''") & "' "
        Next
        strQry &= " Where 1=2 "
        ' -- Load Batch Sizes ----------------------------------
        strQry &= "                 " & Chr(253) & "                " & _
            " Select SignDescr, BatchSize " & _
            " From InsplvlDtl Group by SignDescr, BatchSize Order by SignDescr, BatchSize "
        ' ------------------------------------------------------
        ' -- Load Inspection Level Details ---------------------
        strQry &= "                 " & Chr(253) & "                " & _
            " Select ild.SignDescr, ild.BatchSize, ild.InspHdrID, " & _
            " ild.SampleCode, gds.MainDescr As SampleSizeDescr " & _
            " From InsplvlDtl ild " & _
            " Inner Join GenMst gds on gds.pGenRowID = ild.SampleCode "
        ' ------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        If dt.Rows.Count < 1 Then Return ds.Tables(0)
        ' ========================================================================================================

        ' == Populate Data =======================================================================================
        For intRowLoop = 0 To ds.Tables(1).Rows.Count - 1
            nRow = ds.Tables(0).NewRow()
            strValue = Right(Space(2) & Trim(ds.Tables(1).Rows(intRowLoop).Item("SignDescr")), 2) _
                & Right(Space(10) & Format(ds.Tables(1).Rows(intRowLoop).Item("BatchSize"), "##,##0"), 8)

            nRow("Batch_Size") = Replace(strValue, " ", "&nbsp;")
            For intColLoop = 0 To dt.Rows.Count - 1
                dRow = ds.Tables(2).Select("SignDescr = '" & ds.Tables(1).Rows(intRowLoop).Item("SignDescr") & "' " & _
                    " And BatchSize = " & ds.Tables(1).Rows(intRowLoop).Item("BatchSize") & " " & _
                    " And InspHdrID = '" & dt.Rows(intColLoop).Item("ILID") & "' ")
                If dRow.Length > 0 Then
                    'nRow("'" & Replace(dt.Rows(intColLoop).Item("QLDescr"), "'", "''") & "'") = dRow(0).Item("Accepted")
                    nRow(intColLoop + 1) = Replace(Space(5) & dRow(0).Item("SampleSizeDescr") & Space(5), " ", "&nbsp;")
                Else
                    nRow(intColLoop + 1) = "&nbsp;"
                End If
            Next

            ds.Tables(0).Rows.Add(nRow)
        Next
        ' ========================================================================================================
        InspectionLevelListing = ds.Tables(0)
    End Function
#End Region

#Region " 127 - Generate - Compliance Audit Listing "
    Public Function ComplianceAudit127(ByVal strVendorID As String) As DataTable
        Dim strQry, strValue As String

        strValue = System.String.Empty

        strReportName = "Compliance Audit Listing"

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
            "                           Where (e1.ContextType = '72' And e1.ContextID = ACHdr.pRowID) " & _
            "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If

        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
            "                   Where ( (c1.ContextType = '72' And c1.ContextID = ACHdr.pRowID) ) " & _
            "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
            "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
            "       )) " & _
            " + ' of ' + " & _
            " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
            "                   Where ( (c1.ContextType = '72' And c1.ContextID = ACHdr.pRowID) ) " & _
            "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If
        '===============================================================================================

        ' -- Load Header ---------------------------------------------------------------
        strQry = "Select ISNULL(ACHdr.pRowID,'') as Audit_No, ACHdr.AuditDate As Date_of_Audit, " & _
            " Vendor.DisplayName As Vendor_Name, ISNULL(ACHdr.VendorContact,'') as Vendor_Contact, " & _
            " Location_ = (CASE WHEN ISNULL(ACHdr.LocationID,'') <> '' THEN ISNULL(Loc.DisplayName,'') ELSE ISNULL(MainAdd.DisplayName,'') END), " & _
            " Vendor_City = (CASE WHEN ISNULL(ACHdr.LocationID,'') <> '' THEN ISNULL(Loc.City,'') ELSE ISNULL(MainAdd.City,'') END), " & _
            " Vendor_State = (CASE WHEN ISNULL(ACHdr.LocationID,'') <> '' THEN ISNULL(Loc.State,'') ELSE ISNULL(MainAdd.State,'') END), " & _
            " ISNULL(LocZone.MainDescr,'') As Vendor_Zone, ISNULL(LocCountry.MainDescr,'') As Vendor_Country, " & _
            " " & _
            " " & _
            " " & strValue & " " & _
            " Status = (Case ISNULL(ACHdr.Status,0) When 1 Then 'Approved' Else 'Inprogress' End), " & _
            " ISNULL(ACHdr.MarksObtained,0) as Marks_Obtained, " & _
            " ISNULL(CCri.CriteriaDescr,'') As Grade_Achieved, " & _
            " ISNULL(CCri.CriteriaDescription,'') As Grade_Achieved_Description, " & _
            " ISNULL(CCri.Color,'white') As _H_GradeColor, " & _
            " ISNULL(ACHdr.ComplianceID,'') as _H_ComplianceID, ISNULL(CHdr.Descr,'') as Compliance_, " & _
            " ISNULL(ACHdr.AuditTypeID,'') as _H_AuditTypeID, ISNULL(sys.MainDescr,'') as AuditType, " & _
            " ACHdr.ReauditDate As Date_of_ReAudit, " & _
            " ISNULL(ACHdr.InTime,'') as In_time, ISNULL(ACHdr.OutTime,'') as Out_time," & _
            " ISNULL(Auditor.UserName,'') as Auditor_, " & _
            " ISNULL(Modifier.UserName,'') as ModifierName, ACHdr.recDt As ModifiedOn, " & _
            " ISNULL(Creator.UserName,'') as CreatorName, ACHdr.recAddDt As CreatedOn, " & _
            " ISNULL(Cust.DisplayName,'') as Customer_, ISNULL(ACHdr.Remarks,'') as Remarks " & _
            " From  AssoHeader Vendor " & _
            " Inner Join AssoComplianceHeader ACHdr on ACHdr.AssoMainID = Vendor.AssociateTypeID And ACHdr.VendorID = Vendor.pRowID " & _
            " Left Join ComplianceHeader CHdr on CHdr.pRowID = ACHdr.ComplianceID " & _
            " Left Join ComplianceCriteria CCri on CCri.HdrID = CHdr.pRowID And CCri.pRowID = ACHdr.ComplianceCriteriaID " & _
            " Left Join UserMaster Auditor on Auditor.pUserID = ACHdr.AuditorID " & _
            " Left Join UserMaster Modifier on Modifier.pUserID = ACHdr.recUser " & _
            " Left Join UserMaster Creator on Creator.pUserID = ACHdr.recAddUser " & _
            " Left Join AssoAddress Loc on Loc.pRowID = ACHdr.LocationID And Loc.AssoMainID = Vendor.AssociateTypeID and Loc.AssoID = Vendor.pRowID " & _
            " Left join AssoAddress MainAdd on MainAdd.AssoID = Vendor.pRowID And MainAdd.AddrType='01' " & _
            "       Left Join gdCountry LocCountry On LocCountry.pGenRowID  = ISNULL(Loc.CountryID,MainAdd.CountryID) " & _
            "       Left join GenMst LocZone on LocZone.pGenRowID = ISNULL(Loc.ZoneID,MainAdd.ZoneID) " & _
            " Left Join AssoHeader Cust on Cust.AssociateTypeID = '01' And Cust.pRowID = ACHdr.CustomerID " & _
            " Left Join SysData22 sys on sys.MainID = ACHdr.AuditTypeID  and sys.GenID = '17' " & _
            " Where 1=1 "
        If Trim(strVendorID) <> "" Then strQry &= " And ACHdr.VendorID = '" & strVendorID & "' "
        If ContactType = 2 Then
            strQry &= " And ACHdr.VendorID = '" & ContactID & "' "
        ElseIf ContactType = 1 Then
            strQry &= " And ACHdr.CustomerID = '" & ContactID & "' "
        End If

        '-- Quick Search-------------------------------------------------------------------------
        If Trim(arrParamString(45)) <> "" Then
            strQry = strQry & " and (CHdr.Descr Like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ACHdr.pRowID like '" & Replace(FrontObject.PadZeros(arrParamString(45), 3), "'", "''") & "%' " & _
               " Or Vendor.DisplayName like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ACHdr.VendorContact like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or sys.MainDescr like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or Auditor.UserName like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or CCri.CriteriaDescr like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or CCri.CriteriaDescription like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ACHdr.MarksObtained like '" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or Loc.DisplayName like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or Cust.DisplayName like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ACHdr.Remarks like '%" & Replace(arrParamString(45), "'", "''") & "%' ) "
        End If
        '-- End Quick Search---------------------------------------------------------------------

        '-- Advance Search ----------------------------------------------------------------------
        ' -- Period ------------------------------------
        Select Case Val(arrParamString(24))
            Case 1     ' 1 - Audit Date
                strQry &= " And ACHdr.AuditDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, ACHdr.AuditDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case 2     ' 2 - Reaudit Date
                strQry &= " And Vendor.recEnable = 1 AND ACHdr.Status = 1 AND ACHdr.ReauditDate is not null "
                strQry &= " And ACHdr.ReauditDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, ACHdr.ReauditDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case 98      ' 98 - Date Modified
                strQry &= " And ACHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, ACHdr.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case 99 ' 99 - Date of Creation
                strQry &= " And ACHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, ACHdr.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ------------------------------

        ' -- Audit Type --------------------------------
        If Val(arrParamString(25)) > 0 Then strQry &= " And ACHdr.AuditTypeID = '" & arrParamString(25) & "' "
        ' -- End - Audit Type --------------------------

        ' -- Status ------------------------------------
        If Trim(arrParamString(26)) <> "" And Val(arrParamString(26)) <> "99" Then strQry &= " And ACHdr.Status = '" & Val(arrParamString(26)) & "' "
        ' -- End - Status ------------------------------

        ' -- Show Recent Only  & Reaudit Pending -------
        If Val(arrParamString(27)) > 0 Or Val(arrParamString(28)) > 0 Then
            If Val(arrParamString(27)) > 0 Then
                strQry &= " And Vendor.recEnable = 1 AND ACHdr.Status = 1 AND ACHdr.ReauditDate is not null "
            End If
            strQry &= " And ACHdr.VendorID +'|'+ ACHdr.ComplianceID not in " & _
                "   (Select ACHdr1.VendorID +'|'+ ACHdr1.ComplianceID From AssoComplianceHeader ACHdr1 " & _
                "       Where ACHdr1.VendorID = ACHdr.VendorID And ACHdr1.ComplianceID = ACHdr.ComplianceID  " & _
                "           And ACHdr1.AuditDate >= ACHdr.AuditDate AND ACHdr1.pRowID <> ACHdr.pRowID) "
        End If
        ' -- End - Recent Only  ------------------------

        ' -- Comments ----------------------------------
        Select Case Val(arrParamString(29))
            Case 1        ' Have comments unread
                strQry &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '72' And c1.ContextID = ACHdr.pRowID " & _
                    "                       /* Comment Not Read by User */ " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strQry &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '72' And c1.ContextID = ACHdr.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select
        ' -- End - Comments ----------------------------

        ' -- Selection Criteria ------------------------
        'Customer
        strQry &= FrontObject.GetMultiSelectionHelp("ACHdr.CustomerID", Trim(arrParamString(81)))

        'Vendor
        strQry &= FrontObject.GetMultiSelectionHelp("ACHdr.VendorID", Trim(arrParamString(82)))

        'Location
        strQry &= FrontObject.GetMultiSelectionHelp("ACHdr.LocationID", Trim(arrParamString(83)))

        ' Compliance
        strQry &= FrontObject.GetMultiSelectionHelp("ACHdr.ComplianceID", Trim(arrParamString(84)))

        'Auditor    
        strQry &= FrontObject.GetMultiSelectionHelp("ACHdr.AuditorID", Trim(arrParamString(85)))
        ' -- End - Selection Criteria ------------------

        strQry &= " Order by Date_of_Audit Desc, Compliance_ "
        ds = CommonFxn.GetData(strQry)
        ComplianceAudit127 = ds.Tables(0)
    End Function
#End Region

#Region " QI018 - Generate - Quality Issue Listing "
    Public Function GenerateQIListing() As DataTable
        Dim strSql, strValue, strAllValue, sFilter As String
        Dim dblAmount As Double
        Dim dt As DataTable
        Dim intLoop As Integer

        strReportName = "Quality Issue Listing" : strAllValue = "" : strValue = "" : dblAmount = 0 : sFilter = ""

        ' ---------------------------------------------------------------------------
        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Enclosures'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
            "                           Where (e1.ContextType = '69' And e1.ContextID = Hdr.pRowID) " & _
            "                   )) + ' Enclosure(s)' as Enclosures, "
        Else : strValue &= "0 As Enclosures, "
        End If

        If dtUserColumnName.Select("FieldName='QualityIssue_Item_Ref'").Length > 0 Then
            strValue &= " QualityIssue_Item_Ref = REPLACE(REPLACE(dbo.GetQualityIssueItemRefString(Hdr.pRowID),'<sup>','('),'</sup>',')'), "
        Else : strValue &= "'' As QualityIssue_Item_Ref, "
        End If

        If dtUserColumnName.Select("FieldName='Comment'").Length > 0 Then
            strValue &= "  '' As Comment, "
        End If

        If dtUserColumnName.Select("FieldName='QualityIssue_PO_Ref'").Length > 0 Then
            strValue &= " QualityIssue_PO_Ref = dbo.GetQualityIssuePORefString(Hdr.pRowID), "
        Else : strValue &= "'' As QualityIssue_PO_Ref, "
        End If

        If dtUserColumnName.Select("FieldName='Responsibility'").Length > 0 Then
            strValue &= " Responsibility = dbo.GetQualityIssueResponsibilityString(Hdr.pRowID), "
        Else : strValue &= "'' As Responsibility, "
        End If
        '===============================================================================================

        '===============================================================================================

        strSql = " Select Quality_Issue_No = (CASE WHEN ISNULL(Hdr.QualityIssueNo,'') <> '' Then ISNULL(Hdr.QualityIssueNo,'') Else dbo.RemoveZero(Hdr.pRowID,3) END), " & _
            " Hdr.QualityIssueDt As Issue_Notification_Date, Hdr.QualityReceiptDt As Issue_Receipt_Date, Hdr.IssueDescr As Issue_Description, " & _
            " " & _
            " ISNULL(Asso.DisplayName, '') as Customer, ISNULL(gdDept.MainDescr,'') As Department_, ISNULL(AssoBuy.DisplayName,'') as Buyer_, " & _
            " ISNULL(Ven.DisplayName, '') as Vendor, ISNULL(gdQualityIssueNature.MainDescr,'') As NatureOfIssue, " & _
            " " & _
            " Hdr.StatusDate As ResolutionDate, " & _
            " ResolutionDescr = (Case When ISNULL(Hdr.StatusCancelID,'') <> '' Then ISNULL(GenResolution.MainDescr,'') Else ISNULL(Hdr.StatusCancelDescr,'') End), " & _
            " " & _
            " Hdr.recAddDt, Hdr.recDt, ISNULL(UMAdd.UserName,'') As recAddUserName, ISNULL(UM.UserName,'') As recUserName, " & _
            " " & _
            " " & strValue & " Hdr.pRowID As _H_RowID " & _
            " From QualityIssueHdr Hdr " & _
            " Left Join AssoHeader Asso On Asso.pRowID = Hdr.CustomerID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = Hdr.BuyerID " & _
            " Left Join AssoDepartment Dept on Dept.AssoID = Hdr.CustomerID And Dept.pRowID = Hdr.DepartmentID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = Dept.DeptID " & _
            " Left Join GenMst gdQualityIssueNature On gdQualityIssueNature.pGenRowID = Hdr.QualityIssueNatureID " & _
            " Left Join GenMst GenResolution on Hdr.StatusCancelID = GenResolution.pGenRowID " & _
            " Left join UserMaster UMAdd on UMAdd.pUserID = Hdr.recAddUser " & _
            " Left join UserMaster UM on UM.pUserID = Hdr.recUser " & _
            " Where 1=1 "

        If CommonFxn.User.ContactType = 1 Then          ' Customer
            strSql &= " And Hdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
            ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And Hdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
        ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
            strSql &= " And Hdr.VendorID = '" & CommonFxn.User.ContactID & "' "
        Else
            strSql &= " AND CONVERT(int, [dbo].[GetQualityIssueTeamMode] (Hdr.pRowID, '" & UserID & "')) >= 0 "
        End If

        '' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 96, 97        ' 1 - Issue Notification Date; 2 - Issue Receipt Date; 96 - Issue Entry Date; 97 - Issue Modification Date
                strValue = IIf(Val(arrParamString(24)) = 96, "Hdr.recAddDt", IIf(Val(arrParamString(24)) = 97, "Hdr.recDt", IIf(Val(arrParamString(24)) = 2, "Hdr.QualityReceiptDt", "Hdr.QualityIssueDt")))
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""
            Case 14          ' Date of Comments On
                strSql &= " And Hdr.pRowID in (Select QualityIssueHdrID From QualityIssueCommentDtl Comment Where recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ")"
            Case Else       ' ALL
                ' DO Nothing
        End Select
        '' -- End - Period ----------------------------------------

        '' -- Issue Type ------------------------------------------
        If Val(arrParamString(25)) > 0 Then
            strSql &= " And Hdr.pRowID in (Select qid0.QualityIssueHdrID From QualityIssueItemDtl qid0 " & _
                "   Where qid0.QualityIssueHdrID = Hdr.pRowID " & _
                "       AND qid0.IsRepeat = " & (Val(arrParamString(25)) - 1) & " " & _
                "   ) "
        End If
        '' -- End - Issue Type ------------------------------------

        '' -- Comments --------------------------------------------
        Select Case Val(arrParamString(29))
            Case 1              '' Have Unread Comments
                strSql &= " And [dbo].[GetQualityIssueHavingCommentsUnread] ( Hdr.pRowID, '" & CommonFxn.User.ID & "') > 0 "
            Case 11, 12, 13     '' 11 - Have Critical Comment; 12 - Have Moderate Comment; 13 - Any Comment
                strValue = ""
                If Val(arrParamString(29)) = 11 Then
                    strValue = " AND c1.Visibility < 1 "
                ElseIf Val(arrParamString(29)) = 12 Then
                    strValue = " AND c1.Visibility < 2 "
                Else : strValue = ""
                End If
                strSql &= " And (Select Count(*) from QualityIssueCommentDtl c1 " & _
                    "               Where c1.QualityIssueHdrID = Hdr.pRowID " & strValue & " " & _
                    "           ) > 0 "
        End Select
        '' -- End - Comments --------------------------------------

        '' -- Quick Search ----------------------------------------
        strValue = Trim(arrParamString(46))
        If Trim(strValue) <> "" Then
            sFilter = " HDR.pRowID = '" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "' " & _
                " Or HDR.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or HDR.QualityIssueNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(HDR.IssueDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(Asso.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(Ven.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdDept.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(AssoBuy.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' "

            If Val(arrParamString(30)) = 0 Or Val(arrParamString(30)) = 11 Then
                sFilter &= " Or Hdr.pRowID in (Select d0.QualityIssueHdrID From QualityIssuePODtl d0 " & _
                    "               Inner Join POHdr on POHdr.pRowID = d0.POID " & _
                    "               Where d0.QualityIssueHdrID = Hdr.pRowID " & _
                    "                   And ( POHdr.pRowID = '" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "' " & _
                    "                           Or POHdr.pRowID Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or POHdr.BuyerPONo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or POHdr.IIPONo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                       ) " & _
                    "           ) "
            End If

            If Val(arrParamString(30)) = 0 Or Val(arrParamString(30)) = 14 Then
                sFilter &= " Or Hdr.pRowID in (Select d0.QualityIssueHdrID From QualityIssueTeamDtl d0 " & _
                    "               Inner Join SubTeamHeader sHdr on sHdr.pRowID = d0.SubTeamHdrID " & _
                    "               Where d0.QualityIssueHdrID = Hdr.pRowID " & _
                    "                   And sHdr.UserName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "           ) "
            End If

            If Val(arrParamString(30)) = 0 Or Val(arrParamString(30)) = 21 Then
                sFilter &= " Or Hdr.pRowID in (Select d0.QualityIssueHdrID From QualityIssueItemDtl d0 " & _
                    "               Inner Join POItemHdr on POItemHdr.pRowID = d0.POItemHdrID " & _
                    "               Inner Join ItemMst on ItemMst.pRowID = POItemHdr.ItemID " & _
                    "               Where d0.QualityIssueHdrID = Hdr.pRowID " & _
                    "                   And ( ItemMst.pRowID = '" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "' " & _
                    "                           Or ItemMst.pRowID Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or ItemMst.ItemNo = '" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "' " & _
                    "                           Or ItemMst.ItemNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or ItemMst.ItemDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or ItemMst.IntroCode Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or ItemMst.IntroCode2 Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or ItemMst.ItemBriefDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or POItemHdr.CustomerItemRef Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or POItemHdr.CustomerItemRef2 Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or POItemHdr.CustomerItemDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or POItemHdr.VendorItemRef Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                       ) " & _
                    "           ) "
            End If

            If Val(arrParamString(30)) = 0 Or Val(arrParamString(30)) = 29 Then
                sFilter &= " Or Hdr.pRowID in (Select d0.QualityIssueHdrID From QualityIssueCommentDtl d0 " & _
                    "               Where d0.QualityIssueHdrID = Hdr.pRowID " & _
                    "                   And d0.Description Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "           ) "
            End If

            strSql &= " And ( " & sFilter & " ) "
        End If
        '' -- End - Quick Search ----------------------------------

        '' -- Status ----------------------------------------------
        If Val(arrParamString(31)) < 99 Then strSql &= " And Hdr.Status = '" & Val(arrParamString(31)) & "' "
        '' -- End - Status ----------------------------------------

        ''Search
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.CustomerID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.BuyerID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.DepartmentID", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.QualityIssueNatureID", Trim(arrParamString(85)))
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.StatusCancelID", Trim(arrParamString(86)))

        strSql &= "Order By Hdr.pRowID Desc"
        ' --------------------------------------------------------
        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        dt = ds.Tables(0)

        If dtUserColumnName.Select("FieldName='Comment'").Length > 0 Then
            For intLoop = 0 To dt.Rows.Count - 1
                QualityIssuePopulateComment(dt.Rows(intLoop), Val(arrParamString(47)))
            Next
        End If

        GenerateQIListing = dt
    End Function
    Private Sub QualityIssuePopulateComment(ByVal drQI As DataRow, ByVal intShowNoOfComments As Integer)
        Dim intLoop As Integer
        Dim strSql, strAllValue, strValue As String
        Dim bCommentPrinted As Boolean

        ' -- Load QualityIssue Details ----------------------------------
        ' QualityIssue Comment    
        strSql = " Select " & IIf(intShowNoOfComments > 0, "Top " & intShowNoOfComments, "") & "Comment.pRowID, Comment.Description, " & _
            " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Comment.recAddDt) recDt, " & _
            " DateDiff(d, DateAdd(ss," & CommonFxn.User.TimeDiff & ",Comment.recAddDt), getdate() ) recDayDiff, " & _
            " Comment.recUser, ISNULL(UM.UserName,'') As recUserName, " & _
            " ViewCount = (Select Count(pRowID) From QualityIssueCommentLogDtl CommentLog  " & _
            "               Where CommentLog.QualityCommentHdrID = Comment.pRowID  " & _
            "                   And CommentLog.recUser = '" & CommonFxn.User.ID & "')," & _
            " Comment.Visibility" & _
            " From QualityIssueCommentDtl Comment " & _
            " Left join UserMaster UM on Comment.recUser = UM.pUserID " & _
            " Where Comment.QualityIssueHdrID = '" & Trim(drQI.Item("_h_RowID")) & "' " & _
            " Order by Comment.recAddDt Desc "
        ds = CommonFxn.GetData(strSql)
        ' ------------------------------------------------------------

        If ds.Tables(0).Rows.Count > 0 Then

            ' --Poulate Comment ---------------------------------------
            strAllValue = ""
            If InStr("__06__08__", "_" & Format(intReportMode, "00") & "_") > 0 Then strAllValue &= "<Root>"
            bCommentPrinted = False
            For intLoop = 0 To ds.Tables(0).Rows.Count - 1
                ' Comment on
                If Val(ds.Tables(0).Rows(intLoop).Item("recDayDiff")) > 90 Then
                    strValue = Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "MMM yy")
                ElseIf Val(ds.Tables(0).Rows(intLoop).Item("recDayDiff")) > 0 Then
                    strValue = Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "d-MMM")
                Else : strValue = Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "h:mm tt")
                End If

                '' Print Comment
                If InStr("__06__08__", "_" & Format(intReportMode, "00") & "_") < 1 Then
                    strAllValue &= DisplayCommentTable(Val(ds.Tables(0).Rows(intLoop).Item("ViewCount")), Val(ds.Tables(0).Rows(intLoop).Item("Visibility")), Trim(ds.Tables(0).Rows(intLoop).Item("recUserName")), strValue, Trim(ds.Tables(0).Rows(intLoop).Item("Description")), bCommentPrinted)
                Else
                    bCommentPrinted = intLoop < ds.Tables(0).Rows.Count - 1
                    strAllValue &= "<Table>"
                    strAllValue &= DisplayCommentExcelTable(Val(ds.Tables(0).Rows(intLoop).Item("ViewCount")), Val(ds.Tables(0).Rows(intLoop).Item("Visibility")), Trim(ds.Tables(0).Rows(intLoop).Item("recUserName")), strValue, Trim(ds.Tables(0).Rows(intLoop).Item("Description")), bCommentPrinted)
                    'strAllValue &= DisplayCommentString(Trim(ds.Tables(0).Rows(intLoop).Item("recUserName")), strValue, Trim(ds.Tables(0).Rows(intLoop).Item("Description")), bCommentPrinted)
                    strAllValue &= "</Table>"
                End If
            Next
            If InStr("__06__08__", "_" & Format(intReportMode, "00") & "_") > 0 Then strAllValue &= "</Root>"
            drQI.Item("Comment") = strAllValue
            ' --------------------------------------------------------------
        End If
    End Sub
    Private Function DisplayCommentTable(ByVal iViewTime As Integer, ByVal iVisibility As Integer, ByVal sCommentBy As String, ByVal sCommentOn As String, ByVal sCommentString As String, ByRef bCommentPrinted As Boolean) As String
        Dim sValue, sValue1 As String

        If Trim(sCommentString) = "" Then Return ""

        sValue = ""
        sValue &= "<table border=" & Chr(34) & "0" & Chr(34) & " cellpadding=" & Chr(34) & "1" & Chr(34) & " cellspacing=" & Chr(34) & "0" & Chr(34) & " width=" & Chr(34) & "100%" & Chr(34) & " >"
        sValue &= "<tr>"
        '' Read / Unread
        If iViewTime > 0 Then
            sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.MailRead)
        Else : sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.MailUnread)
        End If
        sValue &= "<td nowrap width=" & Chr(34) & "1%" & Chr(34) & " align=" & Chr(34) & "center" & Chr(34) & " valign=" & Chr(34) & "top" & Chr(34) & " class=" & Chr(34) & "BorderRight " & IIf(bCommentPrinted, "BorderTop", "") & " questions" & Chr(34) & " >"
        sValue &= "<img style=" & Chr(34) & "cursor: pointer" & Chr(34) & " alt=" & Chr(34) & "Comment" & Chr(34) & " src=" & Chr(34) & "" & sValue1 & "" & Chr(34) & " border=" & Chr(34) & "0" & Chr(34) & " />"
        sValue &= "</td>"

        '' Flag
        If iVisibility > 20 Then
            sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)
        ElseIf iVisibility > 10 Then
            sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.StarIcon)
        ElseIf iVisibility > 1 Then
            sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.FlagGrey)
        ElseIf iVisibility = 1 Then
            sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.FlagYellow)
        Else : sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.FlagRed)
        End If
        sValue &= "<td nowrap width=" & Chr(34) & "1%" & Chr(34) & " align=" & Chr(34) & "center" & Chr(34) & " valign=" & Chr(34) & "top" & Chr(34) & " class=" & Chr(34) & "BorderRight " & IIf(bCommentPrinted, "BorderTop", "") & " questions" & Chr(34) & ">"
        sValue &= "<img style=" & Chr(34) & "cursor: pointer" & Chr(34) & " alt=" & Chr(34) & "Visibility" & Chr(34) & " src=" & Chr(34) & "" & sValue1 & "" & Chr(34) & "  border=" & Chr(34) & "0" & Chr(34) & " />"
        sValue &= "</td>"

        If Val(Trim(arrParamString(61))) = 1 Then
            ' Comment By
            sValue &= "<td width=" & Chr(34) & "98%" & Chr(34) & " align=" & Chr(34) & "left" & Chr(34) & " valign=" & Chr(34) & "top" & Chr(34) & " class=" & Chr(34) & "BorderRight " & IIf(bCommentPrinted, "BorderTop", "") & " questions" & Chr(34) & ">" & Trim(sCommentBy) & " wrote on " & Trim(sCommentOn) & "</td>"

            ' Comment On
            'sValue &= "<td nowrap width=" & Chr(34) & "1%" & Chr(34) & " align=" & Chr(34) & "right" & Chr(34) & " valign=" & Chr(34) & "top" & Chr(34) & " class=" & Chr(34) & "" & IIf(bCommentPrinted, "BorderTop", "") & " questions" & Chr(34) & ">&nbsp;" & Trim(sCommentOn) & "</td>"
            sValue &= "</tr>"
            ' Comment
            sValue &= "<tr>"
            sValue &= "<td nowrap width=" & Chr(34) & "1%" & Chr(34) & " align=" & Chr(34) & "center" & Chr(34) & " valign=" & Chr(34) & "top" & Chr(34) & " class=" & Chr(34) & "BorderRight questions" & Chr(34) & ">&nbsp;</td>"
            sValue &= "<td nowrap width=" & Chr(34) & "1%" & Chr(34) & " align=" & Chr(34) & "center" & Chr(34) & " valign=" & Chr(34) & "top" & Chr(34) & " class=" & Chr(34) & "BorderRight questions" & Chr(34) & ">&nbsp;</td>"
            sValue &= "<td align=" & Chr(34) & "left" & Chr(34) & " valign=" & Chr(34) & "top" & Chr(34) & " class=" & Chr(34) & "BorderRight questions" & Chr(34) & ">" & Trim(sCommentString) & "&nbsp;</td>"
            'sValue &= "<td nowrap width=" & Chr(34) & "1%" & Chr(34) & " align=" & Chr(34) & "center" & Chr(34) & " valign=" & Chr(34) & "top" & Chr(34) & " class=" & Chr(34) & "questions" & Chr(34) & ">&nbsp;</td>"
        Else
            ' Comment
            sValue &= "<td align=" & Chr(34) & "left" & Chr(34) & " valign=" & Chr(34) & "top" & Chr(34) & " class=" & Chr(34) & "BorderRight questions" & Chr(34) & ">" & Trim(sCommentString) & "&nbsp;</td>"
        End If

        sValue &= "</tr>"

        sValue &= "</table>"

        bCommentPrinted = True

        Return sValue
    End Function

    Private Function DisplayCommentExcelTable(ByVal iViewTime As Integer, ByVal iVisibility As Integer, ByVal sCommentBy As String, ByVal sCommentOn As String, ByVal sCommentString As String, ByRef bCommentPrinted As Boolean) As String
        Dim sValue, sValue1 As String

        If Trim(sCommentString) = "" Then Return ""

        sValue = ""

        '' Read / Unread
        If iViewTime > 0 Then
            sValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathSysImages) & "read.gif"
        Else : sValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathSysImages) & "unread.gif"
        End If
        sValue &= "<Col1>" & sValue1 & ")S(I)S(20</Col1>"
        
        '' Flag
        If iVisibility > 20 Then
            sValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathSysImages) & "accept.gif"
        ElseIf iVisibility > 10 Then
            sValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathSysImages) & "starred.gif"
        ElseIf iVisibility > 1 Then
            sValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathSysImages) & "flag_grey.gif"
        ElseIf iVisibility = 1 Then
            sValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathSysImages) & "flag_yellow.gif"
        Else : sValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathSysImages) & "flag_red.gif"
        End If
        sValue &= "<Col2>" & sValue1 & ")S(I)S(20</Col2>"

        If Val(Trim(arrParamString(61))) = 1 Then
            ' "Comment By" wrote on "Comment On"
            sValue &= "<Col3>" & Trim(sCommentBy) & " wrote on " & Trim(sCommentOn) & ")S(C)S(20</Col3>"
            sValue &= "</Table>"

            ' Comment
            sValue &= "<Table>"
            sValue &= "<Col1>)S(C)S(2</Col1>"
            sValue &= "<Col2>)S(C)S(2</Col2>"
            sValue &= "<Col3>" & Trim(sCommentString) & ")S(C)S(20</Col3>"
        Else
            ' Comment
            sValue &= "<Col3>" & Trim(sCommentString) & ")S(C)S(20</Col3>"
        End If

        bCommentPrinted = True

        Return sValue
    End Function

    Private Function DisplayCommentString(ByVal sCommentBy As String, ByVal sCommentOn As String, ByVal sCommentString As String, ByRef bCommentPrinted As Boolean) As String
        Dim sValue As String
        If Trim(sCommentString) = "" Then Return ""
        sValue = ""

        sValue &= sCommentBy & " on " & sCommentOn & vbNewLine
        sValue &= sCommentString & IIf(bCommentPrinted, vbNewLine, "")

        bCommentPrinted = True
        Return sValue

    End Function
#End Region

End Class
