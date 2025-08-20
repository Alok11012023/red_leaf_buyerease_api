Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class WIP
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2) As String
    Private strJoinON, strAddOnWhere, strGroupString, sTypeOfReport As String
    Private intReportLevel, intColumnCount As Int16

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        MISReportFx.blnHeaderFreeze = True
        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        arrParamText = MISReportFx.SelectionCriteriaText.Split("|")
        If arrParamText.Length < 40 Then ReDim Preserve arrParamText(39)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
            End If
        Next
        ' ------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------

        ' =================== Load Variables =============================================================
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
        ' ================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        Dim dr() As DataRow

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GetWIPQuery(Trim(arrParamString(1)))
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        GenerateWIPReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String ----------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ---------------------------------------------------------------

    End Sub


#Region " Build Query "
    Public Function GetWIPQuery(ByVal sPOMRPHdrID As String)

        Dim strView, strDateField, strWhere, strQry, strValue, strJoinPOAmt, strPOCur, strJoinVPOAmt, strVPOCur, strJoinMRPAmt, strMRPCur, strPayCur, strJoinPayAmt As String

        strDateField = "" : strWhere = ""

        ' -- Build View ----------------------------------------------------
        strView = " Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "
        ' ------------------------------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next


        ' -- Currency Conversion -----------------------------------------------
        strPOCur = IIf(Val(arrParamString(29)) = 0, "ISNULL(gdPOCurr.ConvINR,1)", "ISNULL(gdPOCurr.ConvUS,1)")
        strVPOCur = IIf(Val(arrParamString(29)) = 0, "ISNULL(gdVPOCurr.ConvINR,1)", "ISNULL(gdVPOCurr.ConvUS,1)")
        strMRPCur = IIf(Val(arrParamString(29)) = 0, "ISNULL(gdMRPCurr.ConvINR,1)", "ISNULL(gdMRPCurr.ConvUS,1)")
        strPayCur = IIf(Val(arrParamString(29)) = 0, "ISNULL(gdPayCurr.ConvINR,1)", "ISNULL(gdPayCurr.ConvUS,1)")

        ' PO Value
        strJoinPOAmt = " Left Join GenCurrecyMst gdPOCurr on gdPOCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdPOCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdPOCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(29)) = 0, "gdPOCurr.ConvINR", "gdPOCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= POHdr.ReciptDate " & _
            "           Order by ConvDate Desc) "

        ' VPO Value
        strJoinVPOAmt = " Left Join GenCurrecyMst gdVPOCurr on gdVPOCurr.GenRowID =  (Case ISNULL(MAV.CurrencyID,'') When '' Then (Select LCurrencyID From CompanyMaster) " & _
            "                           Else ISNULL(MAV.CurrencyID,'') End) " & _
            " 	And gdVPOCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdVPOCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(29)) = 0, "gdVPOCurr.ConvINR", "gdVPOCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= MAV.VPODate " & _
            "           Order by ConvDate Desc) "

        ' MRP Value
        strJoinMRPAmt = " Left Join GenCurrecyMst gdMRPCurr on gdMRPCurr.GenRowID = (Select LCurrencyID From CompanyMaster) " & _
            " 	And gdMRPCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdMRPCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(29)) = 0, "gdMRPCurr.ConvINR", "gdMRPCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= MRP.recAddDt " & _
            "           Order by ConvDate Desc) "

        ' Payment Value
        strJoinPayAmt = " Left Join GenCurrecyMst gdPayCurr on gdPayCurr.GenRowID =  (Case ISNULL(payHdr.CurrencyID,'') When '' Then (Select LCurrencyID From CompanyMaster) " & _
            "                           Else ISNULL(payHdr.CurrencyID,'') End) " & _
            " 	And gdPayCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdPayCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(29)) = 0, "gdPayCurr.ConvINR", "gdPayCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= payHdr.PaymentDate " & _
            "           Order by ConvDate Desc) "


        ' =================== Build Main Queries ==================================================================
        strQry = strView & " " & _
            " PoItemHdr.POID, Isnull(POHdr.BuyerPONo,'') As BuyerPONo, Isnull(POHdr.IIPONO,'') AS IIPONO, POHdr.ReciptDate, POHdr.BuyerPODt, " & _
            " ISNULL(umMR.UserName,'') as MR, ISNULL(POComp.DisplayName,'') As POCompanyDs, POHdr.CustomerID, ISNULL(Cust.DisplayName,'') As Customer, " & _
            " " & _
            " PoItemHdr.pRowID As PoItemHdrID, Isnull(Itm.ItemDescr,'')  As ItemDescr,  MRP.POItemDtlID, POItemDtl.ItemID, " & _
            " ISNULL(PoItemHdr.CustomerItemRef,'') As CustomerItemRef, PoItemHdr.ItemSet, ISNULL(gdColor.MainDescr,'') As ItemColor," & _
            " PoItemHdr.DeliveryDt, PoItemHdr.ConfirmDelDt, ISNULL(PoItemHdr.ShipTargetDt,PoItemHdr.ConfirmDelDt) As ShipTargetDt, PoItemHdr.ExFactory, " & _
            " POItemDtl.EndDt As TnAEndDt, PoItemHdr.Qty As OrderQty, PoItemHdr.Price, (PoItemHdr.Qty * ISNULL(PoItemHdr.AvgPrice,POItemHdr.Price)) * " & strPOCur & " As Amount, " & _
            " " & _
            " MAV.pRowID AS MRPID, MRP.recAddDt As MRPDate, ISNULL(MRP.OverageQty,0) As OverageQty, MRPCost = (MRP.Cost1 + MRP.Cost2 + ISNULL(MRP.Cost8,0) + ISNULL(MRP.Cost9,0)) * " & strMRPCur & " , " & _
            " MRP.Status As MRPStatus, " & _
            " (Case When VPOTypeID='31' Then 'JobWork Order' When VPOTypeID='11' Then 'Process Order' When VPOTypeID='01' Then 'Supplier Order' Else 'Internal Work Order' End) As VPOType, " & _
            " VPO.VPOTypeID, VPO.IIVPONO, VPO.CompanyID, VPO.VendorID, VPO.DelvDate,VPO.DelvPlace, VPO.Status, ISNULL(Co.DisplayName,'') As CompanyDS, " & _
            " (Case When VPOTypeID='36' Then Isnull(PU.MainDescr,'') Else Isnull(Ven.DisplayName,'') End) As VendorDS, " & _
            " Isnull(DPlace.MainDescr,'') As DPlace,ISNULL(Curr.Abbrv,'') As CurrencyDS, " & _
            " (Case When VPO.Status='70' Then 'Approved' When VPO.Status='65' Then 'Closed' When VPO.Status='18' Then 'Hold' When VPO.Status='20' Then 'Ready' Else 'In Process' End) AS VPOStatus, " & _
            " MAV.ValueType, MAV.VPODate, (Isnull(MAV.Value,0) * " & strVPOCur & ") As VPOCost, " & _
            " " & _
            " MAV._OrderpRowID, ISNULL(itmDtl.pRowID,'') As VPOItemDtlID, ISNULL(case When VPO.VPOTypeID in ('31','36') Then InPut.pRowID Else RM.pRowID End,'') As RawMatID, " & _
            " " & _
            " ISNULL(mst.ItemDescr,'') As OutputMat, ISNULL(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') As OutputMat1, " & _
            " ISNULL(OutP.pRowID,'') As OutputMat1RowID, " & _
            " ISNULL(RMat.ItemDescr,'') As InputMat, ISNULL(ItemInp.ItemDescr,ISNULL(ItemMst.ItemDescr,'')) As InputMat1, ISNULL(InPut.numVal1,0) As InputMat1Type, " & _
            " " & _
            " InvNo = ISNULL(Stuff((Select Distinct ', ' + Case LTRIM(RTRIM(InvHdr.InvoiceNo)) When '' Then InvHdr.TempInvoiceNo Else InvHdr.InvoiceNo End + '|' + InvHdr.pRowID From VPOInvoiceHdr InvHdr " & _
            "                       Inner Join VPOInvoicePODtl InvDtl On InvDtl.InvoiceHdrID =  InvHdr.pRowID" & _
            "                       Where(InvDtl.VPOHdrID = VPO.pRowID) " & _
            "                       For xml path('')),1,2,''),''), " & _
            " InvoiceAmt = ISNULL((Select Sum(ISNULL(InvDtl.TotalAmt,0) * " & strVPOCur & ") From VPOInvoicePODtl InvDtl " & _
            "                       Inner Join VPOHdr On VPOHdr.pRowID = InvDtl.VPOHdrID " & Replace(strJoinVPOAmt, "MAV", "VPOHdr") & "Where InvDtl.VPOHdrID = VPO.pRowID),0), " & _
            " " & _
            " PaidAmt = ISNULL((Select Sum(ISNULL(pay.ActualPaidAmt,0) * (" & strPayCur & ")) From PaymentDetailRcptDtl pay " & _
            "                   Inner Join PaymentDetails payHdr On payHdr.pRowID = pay.PaymentDetailID " & _
            "                   " & strJoinPayAmt & _
            "                   Where pay.VPOInvoiceHDrID in (Select Distinct InvoiceHdrID From VPOInvoicePODtl WHere VPOInvoicePODtl.VPOHdrID = VPO.pRowID) " & _
            "           ),0), " & _
            " PaymentID = ISNULL((Select Top 1 payHdr.pRowID From PaymentDetailRcptDtl pay " & _
            "                   Inner Join PaymentDetails payHdr On payHdr.pRowID = pay.PaymentDetailID " & _
            "                   Where pay.VPOInvoiceHDrID in (Select Distinct InvoiceHdrID From VPOInvoicePODtl WHere VPOInvoicePODtl.VPOHdrID = VPO.pRowID) " & _
            "                   Order by payHdr.PaymentDate desc ),''), " & _
            " ISNULL(VPO.AdvPayment_Amt,0) As AdvPayment_Amt, " & _
            " " & _
            " ISNULL(InPut.Qty,0) As InputQty1, ISNULL(RM.TQty,0) As InputQty, " & _
            " MatOrderQty = Case When VPO.VPOTypeID in ('01','11') then ISNULL(itmDtl.OrderQty,0) When VPO.VPOTypeID in ('31','36') then ISNULL(OutP.Qty,0) Else 0 End," & _
            " " & _
            " RecQty = ISNULL((Select SUM(Isnull(CPDTL.AcceptedQty,0)) From ChallanPODtl CPDTL " & _
            "           Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID " & _
            "           Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID And CHDR.TrxType in ('11','13') And CHDR.Status='70' " & _
            "           Where CPDTL.VPOItemDtlID = itmDtl.pRowID And CPDTL.recEnable=1),0), " & _
            " RecQty1 = ISNULL((Select SUM(Isnull(CPDTL.AcceptedQty,0)) From ChallanPODtl CPDTL " & _
            "           Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID " & _
            "           Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID And CHDR.TrxType in ('31','14') And CHDR.Status='70' " & _
            "           Where CPDTL.VPOInputItemDtlID = OutP.pRowID And CPDTL.recEnable=1),0), " & _
            " IssueQty = ISNULL((Select SUM(Isnull(CPDTL.Qty,0)) From ChallanPODtl CPDTL " & _
            "           Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID " & _
            "           Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID And CHDR.TrxType = (case VPO.VPOTypeID when '11' then '23' When '31' Then '24' When '36' THen '26' Else '' End) And CHDR.Status='70' " & _
            "           Where CPDTL.VPOInputItemDTLID = Case When VPO.VPOTypeID in ('31','36') Then InPut.pRowID When VPO.VPOTypeID = '11' Then RM.pRowID Else NULL End And CPDTL.recEnable=1),0), " & _
            " ReturnToQty = ISNULL((Select SUM(Isnull(CPDTL.AcceptedQty,0)) From ChallanPODtl CPDTL " & _
            "           Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID " & _
            "           Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID And CHDR.TrxType in ('33','36') And CHDR.Status='70' " & _
            "           Where CPDTL.VPOItemDtlID = itmDtl.pRowID And CPDTL.recEnable=1),0), " & _
            " ReturnFromQty = ISNULL((Select SUM(Isnull(CPDTL.Qty,0)) From ChallanPODtl CPDTL " & _
            "           Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID " & _
            "           Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID And CHDR.TrxType = (case VPO.VPOTypeID when '11' then '53' When '31' Then '54' Else '' End) And CHDR.Status='70' " & _
            "           Where CPDTL.VPOInputItemDTLID = Case When VPO.VPOTypeID in ('31','36') Then InPut.pRowID When VPO.VPOTypeID = '11' Then RM.pRowID Else NULL End And CPDTL.recEnable=1),0) "
        strQry &= " From MRP_ActualValue MAV " & _
            " Inner Join VPOHdr VPO on VPO.pRowID = MAV._OrderpRowID And MAV.ValueType not in ('GeneralInvoice','IMC') "

        ' PRO, SPO output material
        strQry &= " Left Join VPOItemDtl itmDtl On itmDtl.VPOHdrID = VPO.pRowID And itmDtl.pRowID in (Select VPOItemDtlID From VPOMRPRef Inner Join POMRPCostSheet cs On cs.pRowID = VPOMRPRef.MRPCostSheetID Where VPOItemDtlID = itmDtl.pRowID And cs.POMRPHdrID = MAV.pRowID) " & _
            " Left Join vwMaterialMst mst On mst.pRowID = itmDtl.ItemID "

        ' IWO, JWO output material
        strQry &= " Left Join VPOMRPRef On VPOMRPRef.VPOHdrID = VPO.pRowID  And VPOMRPRef.MRPCostSHeetID in (Select pRowID From POMRPCostSheet Where POMRPHDrID = MAV.pRowID) " & _
            " Left Join VPOOutputMaterialDtl OutP On OutP.VPOMRPRefID = VPOMRPRef.pRowID " & _
            " Left Join ItemMst Item on Item.pRowID=OutP.MaterialID "

        ' PRO input material
        strQry &= " Left Join VPORawMaterial RM On RM.VPOItemDtlID = itmDtl.pRowID " & _
            " Left Join vwMaterialMst RMat on RMat.pRowID=RM.RMaterialID "

        ' IWO, JWO input material
        strQry &= " Left join VPOMRPRef Ref on Ref.VPOHdrID = VPO.pRowID And Ref.MRPCostSHeetID in (Select pRowID From POMRPCostSheet Where POMRPHDrID = MAV.pRowID) " & _
            " Left Join [VPOInputMaterialDtl] InPut On InPut.VPOMRPRefID = Ref.pRowID /*And InPut.numVal1=0*/ " & _
            " Left Join vwMaterialMst ItemInp on ItemInp.pRowID=InPut.MaterialID " & _
            " Left Join ItemMst ItemMst on ItemMst.pRowID=InPut.MaterialID "

        strQry &= " Left JOIN GenMst PU On PU.pGenRowID = VPO.VendorID And PU.GenID='445' And PU.numVal3=1 " & _
            " Left JOIN AssoHeader Ven On Ven.pRowID = VPO.VendorID " & _
            " Left JOIN AssoHeader Co On Co.pRowID = VPO.CompanyID " & _
            " Left Join GenMst DPlace On DPlace.pGenRowID = VPo.DelvPlace And DPlace.GenID='445' " & _
            " Left Join GenMst Curr on Curr.pGenRowID = VPO.CurrencyID " & _
            " Inner Join POMRPHdr MRP on MRP.pRowID=MAV.pRowID " & _
            " Inner Join POItemDtl on POItemDtl.pRowID=MRP.POItemDtlID " & _
            " Inner Join PoItemHdr on PoItemHdr.pRowID=POItemDtl.PoItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID=PoItemHdr.POID " & _
            " Left JOIN AssoHeader POComp On POComp.pRowID = POHdr.CompanyID " & _
            " Left JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
            " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam" & _
            " Left Join ItemMst Itm on Itm.pRowID=POItemDtl.ItemID " & _
            " Left JOin GenMst gdColor On gdColor.pGenRowID = POItemDtl.ColorID "
        strQry &= strJoinON & " " & strJoinVPOAmt & " " & strJoinMRPAmt & " " & strJoinPOAmt & " "
        strQry &= "Where 1=1 And Isnull(MAV.Value,0)>0 " & strAddOnWhere & " "

        ' Period
        If (Val(arrParamString(24)) = 1) Then
            strQry &= " And MRP.recAddDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, MRP.recAddDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ElseIf (Val(arrParamString(24)) = 2) Then
            strQry &= " And POHdr.ReciptDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                           " And DateAdd(d, -1, POHdr.ReciptDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If

        ' Item ID
        'If (Trim(arrParamString(60)) <> "") Then strQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '        " Where POItemDtl.POItemHdrID = POItemHdr.pRowID And POItemDtl.ItemID = '" & Trim(arrParamString(60)) & "') "

        ' Order Type (Initial, Repeat, Promotional)
        If Val(arrParamString(25)) > 0 Then strQry &= " And POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "

        ' -- Order Status ----------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open or On Hold
                strQry &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "
            Case 11                  ' 11 - Open Only
                strQry &= " And Convert(int,POHdr.Status) in (0,70) And Convert(int,POItemHdr.Status) in (0)  "
            Case 20                 ' 20 - Hold
                strQry &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POItemHdr.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
            Case 10                 ' 10 - Pending to Approve
                If MISReportFx.IsPOApprovalEnabled Then strQry &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POItemHdr.Status,0) in (0,20) ) "
            Case 70                 ' 70 - Approved
                If MISReportFx.IsPOApprovalEnabled Then strQry &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POItemHdr.Status,0) in (0,20) ) "

            Case 50                  ' 50 - Cancelled
                strQry &= " And ((POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "
            Case 65                  ' 65 - Closed
                strQry &= " And ( (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "
            Case 95                  ' 95 - Open POos
                strQry &= " And Convert(int,POHdr.Status) in (0) "
            Case 96                  ' 96 - Not Cancelled
                strQry &= " And Convert(int,POHdr.Status) not in (50) AND ISNULL(POItemHdr.Status,0) not in (50) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        '-- End - Order Status ----------------------------------

        Select Case Val(arrParamString(27))
            Case 0                  ' 0 - Open or On Hold
                strQry &= " And Convert(int,MRP.Status) in (0,20,70,75) "

            Case 20                 ' 20 - Hold
                strQry &= " And Convert(int,MRP.Status) = 20 "

            Case 70                 ' 70 - Approved
                strQry &= " And Convert(int,MRP.Status) in (70) "

            Case 75                 ' 75 - Verified
                strQry &= " And Convert(int,MRP.Status) in (75) "

            Case 65                  ' 65 - Closed
                strQry &= " And Convert(int,MRP.Status) = 65 "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        '-- End - Order Status ----------------------------------

        strQry &= " Order By GroupName1, GroupName2, GroupName3, POID, POItemHdrID, POItemDtlID, _OrderpRowID "
        ' ------------------------------------------------------------------
        Return strQry
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue As String
        strSelQry = "" : strValue = ""
        ' == Advance Search ============================================================================

        ' -- Search -------------------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            Select Val(arrParamString(30))
                Case 11             ' 11 - PO
                    strSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "   ) "
                Case 21             ' 21 - Item
                    strSelQry &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                        "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                        "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                        "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                        "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                        "           Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or itm.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   ) " & _
                        "           ) " & _
                        "   ) "

            End Select
        End If
        ' -- Selection Criteria --------------------------------------------

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))              ' Customer
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))                ' Vendor
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))                 ' Buyer
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))                  ' Department
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))                 ' MR (Vendor Contact)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))                  ' Team
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))                  ' MRTeam
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(94))                ' Season
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(95))              ' Currency
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(96))             ' Price Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Itm.ProdID", Trim(arrParamString(91)))               ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(97)))         ' Payment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentDateTerm", Trim(arrParamString(98)))  ' Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Itm.TnAID", Trim(arrParamString(101)))               ' Production Route
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Itm.ComposID", Trim(arrParamString(102)))            ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Itm.QCatgID", Trim(arrParamString(103)))             ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentPort", Trim(arrParamString(104)))     ' Post of Loading
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DischargePort", Trim(arrParamString(105)))    ' Port of Discharge
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Itm.SizeGroupID", Trim(arrParamString(106)))         ' Size Group
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(107)))      ' ProjectName

        ' Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

        ' Vendor Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "Itm.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where gdProd.pGenRowID = Itm.ProdID ##WHERE## )")

        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(90)), "Itm.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
            " Where gdProd.pGenRowID = Itm.ProdID ##WHERE## )")

        ' Base Material Category      
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(99)), "Itm.pRowID in (Select mat.ItemID From vwItemMstMaterials mat " & _
            " Inner Join MaterialMst mm On mm.pRowID = mat.MaterialID " & _
            " Where mat.ItemID = Itm.pRowID ##WHERE## )")

        ' Base Material    
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mat.MaterialID", Trim(arrParamString(100)), "Itm.pRowID in (Select mat.ItemID From vwItemMstMaterials mat " & _
            " Where mat.ItemID = Itm.pRowID ##WHERE## )")

        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Support Functions "
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""

        '' Column Value = 18 => 39
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0
        ' ------------------------------------------------------------------

        ' -- Shift None Value ----------------------------------------------
        strXValueIdx(2) = Val(arrParamString(35))     ' 14
        strXValueIdx(1) = Val(arrParamString(34))     ' 13
        strXValueIdx(0) = Val(arrParamString(33))     ' 12

        If Val(strXValueIdx(1)) <= 0 Then
            strXValueIdx(1) = Val(strXValueIdx(0))
            strXValueIdx(0) = 0
        End If
        If Val(strXValueIdx(2)) <= 0 Then
            strXValueIdx(2) = Val(strXValueIdx(1))
            strXValueIdx(1) = Val(strXValueIdx(0))
            strXValueIdx(0) = 0
        End If
        ' ------------------------------------------------------------------

        ' ---- Determine Report Level --------------------------------------
        intReportLevel = 3
        If strXValueIdx(0) <= 0 Then intReportLevel -= 1
        If strXValueIdx(1) <= 0 Then intReportLevel -= 1
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        ' ------------------------------------------------------------------

        Return strSRJoinON
    End Function
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria As String

        strSelCriteria = MISReportFx.SelectionCriteriaFullText
        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" AndAlso Trim(arrParamString(24)) <> "0" Then
            strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
                & "&nbsp; for the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)
        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region

#Region " WIP Report "
    Private Sub GenerateWIPReport(ByVal intMode As Integer)
        Dim i As Integer
        Dim sLastRow, strAnchor, sVPOTypeID, sVPOID, sInv(), sInvLink, sPaymentLink, sOutputMat As String
        Dim blnRecord, blnVPOChanged, blnIsOutputMatSame As Boolean
        Dim dblVPOTotal, dblInvoiceTotal, dblVPO_GTotal, dblInvoice_GTotal As Decimal
        Dim dblRecQty, dblOutputOrderQty As Double
        Dim dtIn, dtOut As DataTable
        Dim dr() As DataRow
        dblVPO_GTotal = 0 : dblVPOTotal = 0 : sLastRow = "" : i = 0 : sVPOID = "" : sInvLink = "" : sPaymentLink = "" : dblInvoiceTotal = 0 : dblInvoice_GTotal = 0
        sOutputMat = "" : dblRecQty = 0 : dblOutputOrderQty = 0
        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & intColumnCount & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------
        FormatReportColumn(intMode)

        While i < dtTemp.Rows.Count
            blnIsOutputMatSame = False

            If sLastRow <> Trim(dtTemp.Rows(i).Item("MRPID")) Then
                blnRecord = True
                If i > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='Right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='32' width='4%' align='left' valign='top' class='BorderTop BorderRight questext2'>&nbsp;<b>Sub Total</b></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight Bold BorderTop questext2'>&nbsp;" & Format(dblVPOTotal, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questext2'>&nbsp;</td>")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight Bold BorderTop questext2'>" & Format(dblInvoiceTotal, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='8' width='4%' align='left' valign='top' class='BorderTop BorderRightSilver questext2'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                dblVPOTotal = 0
                dblInvoiceTotal = 0
            End If

            sVPOTypeID = Trim(dtTemp.Rows(i).Item("VPOTypeID"))

            If sVPOID <> Trim(dtTemp.Rows(i).Item("_OrderpRowID")) OrElse blnRecord Then
                blnVPOChanged = True
                dblVPOTotal = dblVPOTotal + Val(dtTemp.Rows(i).Item("VPOCost"))
                dblInvoiceTotal = dblInvoiceTotal + Val(dtTemp.Rows(i).Item("InvoiceAmt"))

                dblVPO_GTotal = dblVPO_GTotal + Val(dtTemp.Rows(i).Item("VPOCost"))
                dblInvoice_GTotal = dblInvoice_GTotal + Val(dtTemp.Rows(i).Item("InvoiceAmt"))
            Else
                If sVPOTypeID = "31" OrElse sVPOTypeID = "36" Then
                    i = i + 1
                    Continue While
                End If
            End If

            If Not blnVPOChanged AndAlso dblRecQty = Val(dtTemp.Rows(i).Item("RecQty")) AndAlso sOutputMat = Trim(dtTemp.Rows(i).Item("OutputMat")) AndAlso dblOutputOrderQty = Val(dtTemp.Rows(i).Item("MatOrderQty")) Then
                blnIsOutputMatSame = True
            End If

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            strAnchor = "<a class='questions' href=javascript:CallForm(" & "'BPO','" & dtTemp.Rows(i).Item("POID") & "') >"
            'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='Right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>" & Format(i + 1, "0") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>&nbsp;" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("IIPONO")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("BuyerPONo")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("BuyerPODt"), 0) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ReciptDate"), 0) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("POCompanyDs")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("Customer")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("MR")) & "</a>", "&nbsp;&nbsp;") & "</td>")


            strAnchor = "<a class='questions' href=javascript:CallForm(" & "'POI','" & dtTemp.Rows(i).Item("PoItemHdrID") & "','" & dtTemp.Rows(i).Item("POID") & "') >"
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("ItemDescr")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("CustomerItemRef")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("ItemColor")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("OrderQty")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("Price")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("Amount")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("TnAEndDt"), 0) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("DeliveryDt"), 0) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ConfirmDelDt"), 0) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ShipTargetDt"), 0) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & IIf(blnRecord, strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ExFactory"), 0) & "</a>", "&nbsp;&nbsp;") & "</td>")


            strAnchor = "<a class='questions' href=javascript:CallForm(" & "'MRP','" & dtTemp.Rows(i).Item("MRPID") & "','" & dtTemp.Rows(i).Item("POItemDtlID") & "','','','') >"
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & strAnchor & IIf(blnRecord, Trim(dtTemp.Rows(i).Item("MRPID")), "&nbsp;&nbsp;") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & strAnchor & IIf(blnRecord, MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("MRPDate")), "&nbsp;&nbsp;") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & strAnchor & IIf(blnRecord, Trim(dtTemp.Rows(i).Item("OverageQty")), "&nbsp;&nbsp;") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & strAnchor & IIf(blnRecord, Trim(dtTemp.Rows(i).Item("MRPCost")), "&nbsp;&nbsp;") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "") & " questext2'>" & strAnchor & IIf(blnRecord, Trim(MISReportFx.FrontObject.MRPStatus(Val(dtTemp.Rows(i).Item("MRPStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, True)), "&nbsp;&nbsp;") & "</a></td>")


            If sVPOTypeID = "01" Then
                strAnchor = "<a class='questions' href=javascript:CallForm(" & "'VPO','" & dtTemp.Rows(i).Item("_OrderpRowID") & "','302041000','01','32',2) >"
            ElseIf sVPOTypeID = "11" Then
                strAnchor = "<a class='questions' href=javascript:CallForm(" & "'VPO','" & dtTemp.Rows(i).Item("_OrderpRowID") & "','302044000','11','34',2) >"
            ElseIf sVPOTypeID = "31" Then
                strAnchor = "<a class='questions' href=javascript:CallForm(" & "'VPO','" & dtTemp.Rows(i).Item("_OrderpRowID") & "','302046000','31','36',2) >"
            Else
                strAnchor = "<a class='questions' href=javascript:CallForm(" & "'VPO','" & dtTemp.Rows(i).Item("_OrderpRowID") & "','302048000','36','38',2) >"
            End If

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Trim(dtTemp.Rows(i).Item("VPOType")) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Trim(dtTemp.Rows(i).Item("IIVPONO")) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("VPODate")) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("DelvDate")) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Trim(dtTemp.Rows(i).Item("DPlace")) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Trim(dtTemp.Rows(i).Item("CompanyDS")) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Trim(dtTemp.Rows(i).Item("VendorDS")) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            ' VPO Status
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Trim(dtTemp.Rows(i).Item("VPOStatus")) & "</a>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            ' Advance Payment
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtTemp.Rows(i).Item("AdvPayment_Amt"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            ' VPO Cost
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtTemp.Rows(i).Item("VPOCost"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            ' ----- Invoice ----------------------------------------------------
            sInv = Split(dtTemp.Rows(i).Item("InvNo"), ",")
            For b = 0 To sInv.Length - 1
                If Trim(sInv(b)) = "" Then Continue For
                sInvLink = sInvLink & IIf(Trim(sInvLink) <> "", ",</br> ", "") & "<a class='questions' href=javascript:jsCallMasterForm(" & "'VPOINV','" & Trim(Split(sInv(b), "|")(1)) & "','" & sVPOTypeID & "','301033000') >" & Trim(Split(sInv(b), "|")(0)) & "</a>"
            Next
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, sInvLink & "")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
            sInvLink = ""

            ' Invoice Amt.
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtTemp.Rows(i).Item("InvoiceAmt"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
            ' ------------------------------------------------------------------

            '' ----- Payment ----------------------------------------------------
            'sPaymentLink = "<a class='questions' href=javascript:jsCallMasterForm(" & "'VPOPaymentEntry','302049000','" & Trim(dtTemp.Rows(i).Item("PaymentID")) & "',1) >" & Format(dtTemp.Rows(i).Item("PaidAmt"), "##,##0.00;(##,###.00)") & "</a>"
            'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Left' valign='top' class='BorderRight " & IIf(blnVPOChanged, IIf(blnRecord, "BorderTopSilver", "BorderTop"), "") & " questext2'>")
            'If blnVPOChanged Then MISReportFx.PutValue(MISReportFx.OpenMode, IIf(Trim(dtTemp.Rows(i).Item("PaymentID")) <> "", sPaymentLink, "0.00") & "</a>&nbsp;&nbsp;")
            'MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
            'sPaymentLink = ""
            ' ------------------------------------------------------------------

            If sVPOTypeID = "31" OrElse sVPOTypeID = "36" Then

                dr = dtTemp.Select("_OrderpRowID = '" & Trim(dtTemp.Rows(i).Item("_OrderpRowID")) & "'")

                dtIn = dr.CopyToDataTable().DefaultView.ToTable(True, "InputMat1", "InputQty1", "IssueQty")
                dtOut = dr.CopyToDataTable().DefaultView.ToTable(True, "OutputMat1", "MatOrderQty", "RecQty1")

                For j = 0 To Math.Max(dtIn.Rows.Count, dtOut.Rows.Count) - 1
                    If j > 0 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        For k = 0 To 34
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderRight questext2'></td>")
                        Next
                    End If

                    ' ----- Input Material -------------------------------------
                    If dtTemp.Rows(i).Item("InputMat1Type") = 0 Then
                        strAnchor = "<a class='questions' href=javascript:jsCallMasterForm(" & "'STOCKNAV','302022000','','" & dtTemp.Rows(i).Item("RawMatID") & "',0,'" & IIf(sVPOTypeID = "31", "24", "26") & "'," & IIf(Val(dtTemp.Rows(i).Item("MatOrderQty")) > Val(dtTemp.Rows(i).Item("IssueQty")), 1, 2) & ") >"
                    Else
                        strAnchor = "<a class='questions' href=javascript:jsCallMasterForm(" & "'STOCKNAV','302021000','','" & dtTemp.Rows(i).Item("RawMatID") & "',1,'" & IIf(sVPOTypeID = "31", "24", "26") & "'," & IIf(Val(dtTemp.Rows(i).Item("MatOrderQty")) > Val(dtTemp.Rows(i).Item("IssueQty")), 1, 2) & ") >"
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(blnRecord AndAlso j = 0, "BorderTopSilver", "BorderTop") & " questext2'>")
                    If dtIn.Rows.Count > j Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Trim(dtIn.Rows(j).Item("InputMat1")) & "</a>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnRecord AndAlso j = 0, "BorderTopSilver", "BorderTop") & " questext2'>")
                    If dtIn.Rows.Count > j Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtIn.Rows(j).Item("InputQty1"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnRecord AndAlso j = 0, "BorderTopSilver", "BorderTop") & " questext2'>")
                    If dtIn.Rows.Count > j Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtIn.Rows(j).Item("IssueQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnRecord AndAlso j = 0, "BorderTopSilver", "BorderTop") & " questext2'>")
                    'If dtIn.Rows.Count > j Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtIn.Rows(j).Item("ReturnFromQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                    ' ----- Output Material ------------------------------------
                    strAnchor = "<a class='questions' href=javascript:jsCallMasterForm(" & "'STOCKNAV','302021000','','" & dtTemp.Rows(i).Item("OutputMat1RowID") & "',1,'" & IIf(sVPOTypeID = "31", "14", "31") & "'," & IIf(Val(dtTemp.Rows(i).Item("MatOrderQty")) > Val(dtTemp.Rows(i).Item("RecQty1")), 1, 2) & ") >"

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(blnRecord AndAlso j = 0, "BorderTopSilver", "BorderTop") & " questext2'>")
                    If dtOut.Rows.Count > j Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Trim(dtOut.Rows(j).Item("OutputMat1")) & "</a>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnRecord AndAlso j = 0, "BorderTopSilver", "BorderTop") & " questext2'>")
                    If dtOut.Rows.Count > j Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtOut.Rows(j).Item("MatOrderQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver " & IIf(blnRecord AndAlso j = 0, "BorderTopSilver", "BorderTop") & " questext2'>")
                    If dtOut.Rows.Count > j Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtOut.Rows(j).Item("RecQty1"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver " & IIf(blnRecord AndAlso j = 0, "BorderTopSilver", "BorderTop") & " questext2'>")
                    'If dtOut.Rows.Count > j Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtOut.Rows(j).Item("ReturnToQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
                    ' ----------------------------------------------------------
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                Next

            Else
                ' ----- Input Material -------------------------------------
                If sVPOTypeID = "11" Then
                    strAnchor = "<a class='questions' href=javascript:jsCallMasterForm(" & "'STOCKNAV','302022000','','" & dtTemp.Rows(i).Item("RawMatID") & "',0,'23'," & IIf(Val(dtTemp.Rows(i).Item("MatOrderQty")) > Val(dtTemp.Rows(i).Item("IssueQty")), 1, 2) & ") >"
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "BorderTop") & " questext2'>" & strAnchor & Trim(dtTemp.Rows(i).Item("InputMat")) & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "BorderTop") & " questext2'>" & strAnchor & Format(dtTemp.Rows(i).Item("InputQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "BorderTop") & " questext2'>" & strAnchor & Format(dtTemp.Rows(i).Item("IssueQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;</td>")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", "BorderTop") & " questext2'>" & strAnchor & Format(dtTemp.Rows(i).Item("ReturnFromQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;</td>")

                ' ----- Output Material ------------------------------------
                If sVPOTypeID = "11" OrElse sVPOTypeID = "01" Then
                    strAnchor = "<a class='questions' href=javascript:jsCallMasterForm(" & "'STOCKNAV','302022000','" & dtTemp.Rows(i).Item("VPOItemDtlID") & "','',0,'" & IIf(sVPOTypeID = "11", "13", "11") & "'," & IIf(Val(dtTemp.Rows(i).Item("MatOrderQty")) > Val(dtTemp.Rows(i).Item("RecQty")), 1, 2) & ") >"
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", IIf(Not blnIsOutputMatSame, "BorderTop", "")) & " questext2'>")
                If Not blnIsOutputMatSame Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Trim(dtTemp.Rows(i).Item("OutputMat")) & "</a>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(blnRecord, "BorderTopSilver", IIf(Not blnIsOutputMatSame, "BorderTop", "")) & " questext2'>")
                If Not blnIsOutputMatSame Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtTemp.Rows(i).Item("MatOrderQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver " & IIf(blnRecord, "BorderTopSilver", IIf(Not blnIsOutputMatSame, "BorderTop", "")) & " questext2'>")
                If Not blnIsOutputMatSame Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtTemp.Rows(i).Item("RecQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver " & IIf(blnRecord, "BorderTopSilver", IIf(Not blnIsOutputMatSame, "BorderTop", "")) & " questext2'>")
                'If Not blnIsOutputMatSame Then MISReportFx.PutValue(MISReportFx.OpenMode, strAnchor & Format(dtTemp.Rows(i).Item("ReturnToQty"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If

            dblRecQty = Val(dtTemp.Rows(i).Item("RecQty"))
            sOutputMat = Trim(dtTemp.Rows(i).Item("OutputMat"))
            dblOutputOrderQty = Val(dtTemp.Rows(i).Item("MatOrderQty"))

            sLastRow = Trim(dtTemp.Rows(i).Item("MRPID"))
            sVPOID = Trim(dtTemp.Rows(i).Item("_OrderpRowID"))
            blnVPOChanged = False
            blnRecord = False
            i = i + 1
        End While

        ' ----- Print Sub Total for last PO ------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='Right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='32' width='4%' align='left' valign='top' class='BorderTop BorderRight questext2'>&nbsp;<b>Sub Total</b></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight Bold BorderTop questext2'>&nbsp;" & Format(dblVPOTotal, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questext2'>&nbsp;</td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight Bold BorderTop questext2'>" & Format(dblInvoiceTotal, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='8' width='4%' align='left' valign='top' class='BorderTop BorderRightSilver questext2'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' ---- Print Summary - Grand Totals ---------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='32' align='left' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>Grand Total</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dblVPO_GTotal < 0, "style='color:red;'", "") & "class='BorderRightSilver  BorderTop questext2 Bold'>&nbsp;" & Format(IIf(dblVPO_GTotal < 0, dblVPO_GTotal * -1, dblVPO_GTotal), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2 Bold'></td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dblInvoice_GTotal < 0, "style='color:red;'", "") & "class='BorderRightSilver BorderTop questext2 Bold'>" & Format(IIf(dblInvoice_GTotal < 0, dblInvoice_GTotal * -1, dblInvoice_GTotal), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='8' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='42' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading, strValueType As String

        strColumnHeading = "MRP No"

        ' ----- Value in US$ / Rs. ---------------------------------------------
        If Val(arrParamString(29)) = 0 Then
            strValueType = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
        Else
            strValueType = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        End If

        intColumnCount = 12
        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr height='28'>")
        'MISReportFx.PutValue(intMode, "<td width='2%' rowspan='2' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='7' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>PO Details</td>")
        MISReportFx.PutValue(intMode, "<td align=center colspan='11' rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Item Details</td>")
        MISReportFx.PutValue(intMode, "<td align=center colspan='5' rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>MRP Details</td>")
        MISReportFx.PutValue(intMode, "<td align=center colspan='18' rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Order Details</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        MISReportFx.PutValue(intMode, "<tr height='28'>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>PO No</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Buyer Po No</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Buyer Po Date</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Receipt Date</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Company</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Customer</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>MR</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Item</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Customer Item Ref</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Item Color</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Order Qty</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Price</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Amount (" & strValueType & ")</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>TnA End Date</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Delivery Date</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Confirm Delivery Date</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Shipment Target Date</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Ex-Factory</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>MRP No</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>MRP Date</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Overage Qty.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Total Cost (" & strValueType & ")</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>MRP Status</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Order Type</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Order No</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Order Date</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Delivery Date</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Delivery Place</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Company</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Particulars</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Status</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Advance Payment (" & strValueType & ")</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Value in " & strValueType & "</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Invoice No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Invoice Amt. (" & strValueType & ")</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Raw/Input Material</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Qty.</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Issue Qty.</td>")
        'MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Return Qty.</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Output Material</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Order Qty.</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Received Qty.</td>")
        'MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Return Qty.</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
#End Region
End Class
