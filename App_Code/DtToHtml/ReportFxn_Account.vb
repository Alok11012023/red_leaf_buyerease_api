Partial Public Class ReportFxn

#Region " 022 - Generate - Payment Listing "
    Public Function GeneratePaymentListing() As DataTable
        Dim strSql, strValue As String

        strReportName = "Payment Listing"

        strSql = " Select t.*, t.LCAmount - Payment_Receipt_Amount As LCBalanceAmount From (" & _
            " Select InvoiceHdr.pRowID As _h_pRowID, ISNULL(Cust.DisplayName,'') as Customer, " & _
            " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(lrST.UserName,'') as LR, " & _
            " InvoiceHdr.InvNo As Invoice_Number, InvoiceHdr.InvDt  As Invoice_Date, " & _
            " VesselAWBDtl.AWBNO AS AWB_No, VesselAWBDtl.AWBDate As AWB_Date, VesselHeader.ActETD As Sailed_out, " & _
            " ISNULL(InvoiceHdr.vInvoiceValue, 0) As Invoice_Value, " & _
            " " & _
            " IC_Sr_No = (CASE cust.ICNumber WHEN 2 then ISNULL(InvoiceHdr.ICSeqNo1,0) WHEN 7 THEN '' ELSE ISNULL(InvoiceHdr.ICSeqNo,0) END), " & _
            " IC_No = (CASE WHEN ISNULL(InvoiceHdr.ICNo,'') <> '' OR ISNULL(cust.ICNumber,0) = 7 THEN ISNULL(InvoiceHdr.ICNo,'') " & _
            "               ELSE dbo.GetInvoiceICNo( cust.ICFormat, cust.ICNumber, InvoiceHdr.ICSeqNo, InvoiceHdr.ICSeqNo1,  InvoiceHdr.ICNo,'" & Replace(Trim(CommonFxn.Company.Company.Item("CompanyAbbrv")), "'", "''") & "', Zone.Abbrv, Right(Datepart(yy,InvoiceHdr.InvDt),2)," & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~64")) & ") " & _
            "           END ), " & _
            " " & _
            " InvoiceHdr.CommissionDt As Commission_Note_Date, InvoiceHdr.FCRNo As FCR_No, InvoiceHdr.FCRDate as FCR_Date, InvoiceHdr.PaymentDueDt As Payment_Due_Date, " & _
            " DateDiff( day, InvoiceHdr.PaymentDueDt, getdate()) As No_of_Days_Overdue, " & _
            " InvoiceHdr.DocSentDt As Document_Sent_Date, InvoiceHdr.DocRcptDt  As Document_Receiving_Date, " & _
            " InvoiceHdr.PayDt As Payment_Receipt_Date, ISNULL(InvoiceHdr.vPaid,0) As Payment_Receipt_Amount, " & _
            " ISNULL(InvoiceHdr.vPaidBC,0) As Bank_Charges, Net_Payment_Receipt_Amount = (ISNULL(InvoiceHdr.vPaid,0) - ISNULL(InvoiceHdr.vPaidBC,0)), " & _
            " Claims_Adjusted = ISNULL((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = InvoiceHdr.pRowID), 0), " & _
            " ISNULL(InvoiceHdr.vInvoiceValue, 0) - ISNULL(InvoiceHdr.vPaid,0) - ISNULL((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = InvoiceHdr.pRowID), 0) As Balance_to_Receive, " & _
            " LCAmount = (Select Sum((Hdr.Price - Hdr.LDP) * InvoicePODtl.ShippedQty) " & _
            "           From InvoicePODtl Inner Join POItemHdr Hdr On Hdr.pRowID = InvoicePODtl.POItemHDrID " & _
            "           Where InvoicePODtl.InvHdrID = InvoiceHdr.pRowID ) " & _
            "" & _
            " From InvoiceHdr " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = InvoiceHdr.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = InvoiceHdr.VendorID " & _
            " Inner Join GenMSt GenP On GenP.pGenRowID = InvoiceHdr.PaymentID " & _
            " Inner Join VesselAWBDtl On VesselAWBDtl.pRowID = InvoiceHdr.AWBNO " & _
            " Inner Join VesselHeader On VesselHeader.pRowID = VesselAWBDtl.VesselHdrID " & _
            " Left Join SubTeamHeader lrST on lrST.pRowID = InvoiceHdr.LRID " & _
            " Left join AssoAddress CustZ on CustZ.AddrType='01' And CustZ.AssoID = Cust.pRowID " & _
            " Left join GenMst Zone on Zone.GenID = '205' And CustZ.ZoneID = Zone.pGenRowID " & _
            " Where InvoiceHdr.AWBNO Is Not Null and VesselHeader.ACTETD IS Not Null "

        If ContactType > 0 Then
            strSql &= " And " & IIf(ContactType = 2, "InvoiceHdr.VendorID", "InvoiceHdr.CustomerID") _
                & " = '" & ContactID & "' "
            If CommonFxn.User.ContactType = 2 Then strSql &= " And Convert(int, InvoiceHdr.POType) <> 41 "
            'If Trim(AssoContactID) <> "" Then
            '    strSql &= " And InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePODtl InvDtl " & _
            '        "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
            '        "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
            '        "               Where InvDtl.InvHdrID = InvoiceHdr.pRowID " & _
            '        "                   And " & IIf(ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
            '        "                               = '" & Trim(AssoContactID) & "' ) "
            'End If
        End If

        ' -- Selection Criteria ----------------------------------
        ' Period
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1        ' Date of Invoice
                strValue = "InvoiceHdr.InvDt"
            Case 11          ' Date of AWB
                strValue = "VesselAWBDtl.AWBDate"
            Case 12          ' Date of AWB
                strValue = "VesselHeader.ActETD"
            Case 19         ' Commission Note Date
                strValue = "InvoiceHdr.CommissionDt"
            Case 21         ' FCR Date
                strValue = "InvoiceHdr.FCRDate"
            Case 22         ' Payment Due
                strValue = "InvoiceHdr.PaymentDueDt"
            Case 23         ' Doc Sent Due
                strValue = "InvoiceHdr.DocSentDt"
            Case 24         ' Confirm Rec Date
                strValue = "InvoiceHdr.DocRcptDt"
            Case 25         ' Payment Receipt Date
                strValue = "InvoiceHdr.PayDt"
            Case Else       ' ALL
                ' DO Nothing
        End Select
        If Trim(strValue) <> "" Then
            strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""
        End If

        'Status
        Select Case Val(arrParamString(25))
            Case 0        ' Payment Not Received
                strSql &= " And InvoiceHdr.PayDt is null "
            Case 1        ' FCR Not Define
                strSql &= " And InvoiceHdr.FCRDate is null "
            Case 2        ' Docs Sent Date
                strSql &= " And InvoiceHdr.DocSentDt is null "
            Case 3        ' Docs Not Recipt
                strSql &= " And InvoiceHdr.DocRcptDt is null "
            Case 18       ' Commission Note Pending
                strSql &= " And InvoiceHdr.CommissionDt is null "
            Case 19       ' Commission Note Raised
                strSql &= " And InvoiceHdr.CommissionDt is not null "
            Case Else        'All
        End Select

        ' Comments
        Select Case Val(arrParamString(26))
            Case 1        ' Have comments unread
                strSql &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '68' And c1.ContextID = InvoiceHdr.pRowID " & _
                    "                       /* Comment Not Read by User */ " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '68' And c1.ContextID = InvoiceHdr.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select

        ' PO Level
        If Trim(arrParamString(28)) <> "" Then
            strSql &= " And InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                       "Inner Join POItemHdr POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID " & _
                       "Inner Join POHdr PoHdr on POhdr.pRowId=POItemHdr.POID " & _
                       " where  POHdr.POLevelID = '" & Trim(arrParamString(28)) & "') "
        End If
        '--------------------------------------------------------------------------------------

        'Search
        strSql &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, InvoiceHdr.POType) < 50 Then ISNULL(InvoiceHdr.CustomerID,'') Else ISNULL(InvoiceHdr.CompanyID,'') End)", arrParamString(81))
        strSql &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, InvoiceHdr.POType) < 20 Or Convert(int, InvoiceHdr.POType) > 50 Then ISNULL(InvoiceHdr.VendorID,'') Else ISNULL(InvoiceHdr.CompanyID,'') End)", arrParamString(82))
        strSql &= FrontObject.GetMultiSelectionHelp("InvoiceHdr.LRID", arrParamString(83))
        strSql &= FrontObject.GetMultiSelectionHelp("InvoiceHdr.CurrencyID", arrParamString(84))

        'If Trim(arrParamString(81)) <> "" Then strSql &= " and (Case When Convert(int, InvoiceHdr.POType) < 50 Then ISNULL(InvoiceHdr.CustomerID,'') Else ISNULL(InvoiceHdr.CompanyID,'') End) " & _
        '" " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")

        'If Trim(arrParamString(82)) <> "" Then strSql &= " and (Case When Convert(int, InvoiceHdr.POType) < 20 Or Convert(int, InvoiceHdr.POType) > 50 Then ISNULL(InvoiceHdr.VendorID,'') Else ISNULL(InvoiceHdr.CompanyID,'') End) " & _
        '" " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

        'If Trim(arrParamString(83)) <> "" Then strSql &= " and InvoiceHdr.LRID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
        'If Trim(arrParamString(84)) <> "" Then strSql &= " and InvoiceHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
        Dim strItem As String
        strItem = Trim(arrParamString(43))

        'Search On Combo
        strValue = Trim(arrParamString(43))
        If Trim(strValue) <> "" Then
            Select Case Val(arrParamString(27))
                Case 0                          'Customer
                    strSql &= " and Cust.DisplayName like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                Case 1                         'Vendor 
                    strSql &= " and Ven.DisplayName like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                Case 2                         'Inv No
                    strSql &= " and InvoiceHdr.InvNo like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                Case 3                         'AWB No
                    strSql &= " and VesselAWBDtl.AWBNO like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                Case 4                        ' Purchase Order
                    strSql &= " And InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                         " Inner Join POItemHdr ItemHdr On ItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                         " Inner Join POHdr POHdr On POHdr.pRowID = ItemHdr.POID " & _
                         " Where InvDtl.InvHdrID = InvoiceHdr.pRowID " & _
                         "       And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         "           Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         "           Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         "           Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         "           Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                         "           ) " & _
                         "       ) "
                Case 5                          ' Item
                    strSql &= " and InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                       " Inner Join POItemHdr POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID " & _
                       " Left Join ItemMst ItemMst On ItemMst.pRowID = POItemHdr.ItemID  " & _
                       " Where InvDtl.InvHdrID = InvoiceHdr.pRowID " & _
                       "       And (ItemMst.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or ItemMst.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "           Or ItemMst.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           ) " & _
                        "       ) "
            End Select
        End If
        strSql &= " )t "
        strSql &= " Order By _h_pRowID desc"
        ' --------------------------------------------------------
        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        GeneratePaymentListing = ds.Tables(0)
    End Function
#End Region

#Region " 025 - Generate - Claim Listing "
    Public Function GenerateClaimListing() As DataTable
        Dim intLoop1, intLoop2 As Integer
        Dim strSql, strValue, strAllValue As String
        Dim dblAmount As Double
        Dim dt As DataTable

        strReportName = "Claim Listing" : strAllValue = "" : strValue = "" : dblAmount = 0
        ' ---------------------------------------------------------------------------

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
            "                           Where (e1.ContextType = '69' And e1.ContextID = Hdr.pRowID) " & _
            "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If

        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
            "                   Where ( (c1.ContextType = '69' And c1.ContextID = Hdr.pRowID) ) " & _
            "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
            "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
            "       )) " & _
            " + ' of ' + " & _
            " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
            "                   Where ( (c1.ContextType = '69' And c1.ContextID = Hdr.pRowID) ) " & _
            "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If
        '===============================================================================================

        strSql = " Select Hdr.pRowID As _h_RowID, Hdr.ClaimNo As Temporary_Claim_Number, " & _
            " Hdr.OwnNo as Claim_Number, Hdr.ClaimDt As Date_of_Claim, ISNULL(gdClaimType.MainDescr,'') As Claim_Type_, " & _
            " " & strValue & " " & _
            " ISNULL(Asso.DisplayName, '') as Customer, ISNULL(AssoBuy.DisplayName,'') as Buyer_, " & _
            " ISNULL(gdDept.MainDescr,'') As Department_, ISNULL(Ven.DisplayName, '') as Vendor, " & _
            " ISNULL(POItemHdr.CustomerItemRef,ISNULL(SampleRqstHdr.CustRefNo,'')) As Customer_Reference_Number, " & _
            "  " & _
            " Convert(varchar(max), dbo.GetClaimItemRefString(Hdr.pRowID) ) As Claim_Against_ItemRef, " & _
            " Convert(varchar(max), dbo.GetClaimPORefString(Hdr.pRowID) ) As Claim_Against_POs, " & _
            " Convert(varchar(max), dbo.GetClaimPOTeamString(Hdr.pRowID) ) As PO_Division, " & _
            " Convert(varchar(max), dbo.GetClaimInvoiceRefString(Hdr.pRowID) ) As Claim_Against_Invoices, " & _
            "  " & _
            " ISNULL( (case ISNULL(GenC.Abbrv, '') When '' then ISNULL(GenC.MainDescr,'') else ISNULL(GenC.Abbrv, '') end ), '') as Currency_, " & _
            " Hdr.ClaimAmt + Hdr.BHClaimAmt As Total_Claim_Amount, Hdr.BHClaimAmt As Self_Claim_Amount, Hdr.ClaimAmt As Vendor_Claim_Amount, " & _
            " " & _
            " Convert(varchar(max), dbo.GetClaimAdjustedInvoiceRefString(Hdr.pRowID) ) As Settled_via_Invoices, " & _
            " Amount_Adjusted_via_Invoice_Receipts = ISNULL((Select SUM(aDtl.AdjustNow) From ClaimAdjustDtl aDtl Where aDtl.ClaimHdrID = Hdr.pRowID),0), " & _
            " " & _
            " Convert(varchar(max), dbo.GetClaimAdjustedChequeRefString(Hdr.pRowID,0) ) As Settled_via_Cheques, " & _
            " /* Hdr.ChqNo As Cheque_Number, Hdr.ChqDt As Cheque_Date, Hdr.ChqBank As Drawn_on, */ " & _
            " Hdr.ChqAmt As Cheque_Amount, " & _
            " Hdr.OtherAmt As Settled_via_Credit_Note, Hdr.Balance As Balance_to_Settle, " & _
            " " & _
            " Convert(varchar(max), dbo.GetClaimAdjustedCommissionInvoiceRefString(Hdr.pRowID) ) As Settled_via_Commission_Invoices, " & _
            " Amount_Adjusted_via_Commission_Invoices = ISNULL((Select SUM(aDtl.AdjustNow) From ClaimBHAdjustDtl aDtl Where aDtl.ClaimHdrID = Hdr.pRowID),0), " & _
            " Convert(varchar(max), dbo.GetClaimAdjustedChequeRefString(Hdr.pRowID,1) ) As Settled_via_Self_Cheques, " & _
            " Hdr.BHChqAmt As Self_Cheque_Amount, " & _
            " Hdr.BHOtherAmt As Settled_via_Self_Credit_Note, Hdr.BHBalance As Balance_to_Settle_Self, " & _
            " " & _
            " Hdr.Remarks " & _
            " From ClaimHdr Hdr " & _
            " Left Join GenMst cType On cType.pGenRowID = Hdr.ClaimTypeID And cType.GenID = '352' " & _
            " Left Join AssoHeader Asso On Asso.pRowID = Hdr.CustomerID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = Hdr.BuyerID " & _
            " Left Join AssoDepartment Dept on Dept.AssoID = Hdr.CustomerID And Dept.pRowID = Hdr.DepartmentID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = Dept.DeptID " & _
            " Left Join GenMst GenC On GenC.pGenRowID = Hdr.Currency " & _
            " Left Join GenMst gdClaimType On gdClaimType.pGenRowID = Hdr.ClaimTypeID " & _
            " Left Join POItemHdr On POItemHdr.pRowID = Hdr.CustRefNoPO " & _
            " Left Join SampleRqstHdr On SampleRqstHdr.pRowID = Hdr.CustRefNoSamp " & _
            " Where 1=1 " & _
            "   And ISNULL(cType.numVal1,0) = " & IIf(Val(arrParamString(62)) > 0, "1", "0") & " "
        If ContactType = 1 Then          ' Customer
            strSql &= " And Hdr.CustomerID = '" & ContactID & "' "
            If Trim(AssoContactID) <> "" Then strSql &= " And Hdr.BuyerID = '" & Trim(AssoContactID) & "' "
        ElseIf ContactType = 2 Then      ' Vendor
            strSql &= " And Hdr.VendorID = '" & ContactID & "' "
        End If

        '' -- Quick Search ----------------------------------------
        strValue = ""
        ''Search to be Check fOr User PO Wise NT
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strSql = strSql & " And (Hdr.ClaimNo Like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                " Or ISNULL(Hdr.OwnNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(POItemHdr.CustomerItemRef,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(POItemHdr.CustomerItemRef2,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(SampleRqstHdr.CustRefNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(GenC.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(GenC.Abbrv,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(Asso.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(Ven.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(AssoBuy.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or Hdr.pRowID in (Select ClaimPO.ClaimHdrID From ClaimPODtl ClaimPO " & _
                "               Inner Join POHdr on POHdr.pRowID = ClaimPO.POID " & _
                "               Where ClaimPO.ClaimHdrID = Hdr.pRowID " & _
                "                   And ( POHdr.BuyerPONo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           Or ISNULL(POHdr.FileNumber,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           Or POHdr.IIPONo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           Or POHdr.pRowID Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           Or POHdr.pRowID Like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                "                           ) " & _
                "           ) " & _
                " Or Hdr.pRowID in (Select ClaimInv.ClaimHdrID From ClaimInv " & _
                "               Inner Join InvoiceHdr Inv on Inv.pRowID = ClaimInv.InvID " & _
                "               Left Join VesselAWBDtl Awb On Awb.pRowID = Inv.AwbNo " & _
                "               Where ClaimInv.ClaimHdrID = Hdr.pRowID " & _
                "                   And ( Inv.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           Or Awb.AwbNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           ) " & _
                "           ) " & _
                " Or Hdr.pRowID in (Select ClaimAdjust.ClaimHdrID From ClaimAdjustDtl ClaimAdjust " & _
                "               Inner Join InvoiceHdr Inv on Inv.pRowID = ClaimAdjust.InvID " & _
                "               Inner Join VesselAWBDtl Awb On Awb.pRowID = Inv.AwbNo " & _
                "               Inner Join VesselHeader VHdr On VhDr.pRowID = Awb.VesselHdrID " & _
                "               Where ClaimAdjust.ClaimHdrID = Hdr.pRowID " & _
                "                   And ( Inv.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           Or Awb.AwbNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           ) " & _
                "           ) " & _
                " Or Hdr.pRowID in (Select ClaimAdjust.ClaimHdrID From ClaimBHAdjustDtl ClaimAdjust " & _
                "               Inner Join DNDtl On DNDtl.pRowID = ClaimAdjust.DNDtlID " & _
                "               Inner Join DNHdr On DNHdr.pRowID = DNDtl.DNHdrID " & _
                "               Inner Join InvoiceHdr iHdr On iHdr.pRowID = DNDtl.InvHdrID " & _
                "               Where ClaimAdjust.ClaimHdrID = Hdr.pRowID " & _
                "                   And ( iHdr.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           Or DNHdr.DNNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           Or DNHdr.DNRefNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "                           ) " & _
                "           ) " & _
                " ) "
        End If
        '' --------------------------------------------------------

        '' -- Advance Search --------------------------------------
        ' Period
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1        ' Date of Claim
                strValue = "Hdr.ClaimDt"
            Case 98        ' Date of Creation
                strValue = "Hdr.recAddDt"
            Case 99          ' Date of Modification
                strValue = "Hdr.recDt"
            Case Else       ' ALL
                ' DO Nothing
        End Select
        If Trim(strValue) <> "" Then
            strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""
        End If

        ' Status
        Select Case Val(arrParamString(25))
            Case 1      ' Pending
                strSql &= " And Convert(int,Hdr.Balance+Hdr.BHBalance) > 0 "
            Case 2      ' Settled
                strSql &= " And Convert(int,Hdr.Balance+Hdr.BHBalance) <= 0 "
            Case 11     ' Pending (Self)
                strSql &= " And Convert(int,Hdr.BHBalance) > 0 "
            Case 12     ' Settled (Self)
                strSql &= " And Convert(int,Hdr.BHBalance) <= 0 "
            Case 21     ' Pending (Vendor)
                strSql &= " And Convert(int,Hdr.Balance) > 0 "
            Case 22     ' Settled (Vendor)
                strSql &= " And Convert(int,Hdr.Balance) <= 0 "
        End Select

        ' Comments
        Select Case Val(arrParamString(26))
            Case 1        ' Have comments unread
                strSql &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '69' And c1.ContextID = Hdr.pRowID " & _
                    "                       /* Comment Not Read by User */ " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '69' And c1.ContextID = Hdr.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select

        ''Search
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.CustomerID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp(" Hdr.VendorID  ", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.BuyerID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.DepartmentID", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.Currency", Trim(arrParamString(85)))

        '' Division
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(86)), "Hdr.pRowID in (Select ClaimPO.ClaimHdrID From ClaimPODtl ClaimPO " & _
                 "               Inner Join POHdr on POHdr.pRowID = ClaimPO.POID " & _
                 "               Where ClaimPO.ClaimHdrID = Hdr.pRowID ##WHERE## ) ")

        '' Claim Type
        strSql &= FrontObject.GetMultiSelectionHelp("Hdr.ClaimTypeID", Trim(arrParamString(87)))

        strSql &= "Order By Hdr.pRowID Desc"
        ' --------------------------------------------------------
        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        dt = ds.Tables(0)

        GenerateClaimListing = dt
        Exit Function

        If dtUserColumnName.Select("(FieldName='Claim_Against_POs' " & _
                " Or FieldName='Claim_Against_Invoices' " & _
                " Or FieldName='Settled_via_Invoices' " & _
                " Or FieldName='Amount_Adjusted_via_Invoice_Receipts' " & _
                " Or FieldName='Balance_to_Settle')").Length < 1 Then

            GenerateClaimListing = dt
            Exit Function
        End If


        For intLoop1 = 0 To dt.Rows.Count - 1

            ' -- Load Claim Details ----------------------------------
            ' Claim Against Item
            strSql = " Select Itm.pRowID, Itm.ClaimHdrID, ISNULL(Itm.CustRefNoPO,'') as CustRefNoPO, ISNULL(Itm.CustRefNoSamp, '') as CustRefNoSamp, " & _
                " CustRefNo = ISNULL((Case ISNULL(CustRefNoSamp, '') When '' Then (Select CustomerItemRef From POItemHdr Where pRowID = Itm.CustRefNoPO) " & _
                "         Else (Select CustRefNo From SampleRqstHdr Where SampleRqstHdr.pRowID = Itm.CustRefNoSamp) " & _
                "         End),'') " & _
                " From ClaimItemDtl Itm " & _
                " Where ClaimHdrID =  '" & dt.Rows(intLoop1).Item("_h_RowID") & "' "
            ' Claim Against POs
            strSql &= "             " & Chr(253) & "                " & _
                " Select POHdr.BuyerPONo, ISNULL(POHdr.RevisionNumber,'') As RevisionNumber, POHdr.IIPONo, POHdr.pRowID " & _
                " From ClaimPODtl ClaimPO " & _
                " Inner Join POHdr on POHdr.pRowID = ClaimPO.POID " & _
                " Where ClaimPO.ClaimHdrID = '" & dt.Rows(intLoop1).Item("_h_RowID") & "' " & _
                " Order by POHdr.BuyerPONo, POHdr.IIPONo "
            ' Claim Against Invoices
            strSql &= "             " & Chr(253) & "                " & _
                " Select Inv.InvNo From ClaimInv" & _
                " Inner Join InvoiceHdr Inv on Inv.pRowID = ClaimInv.InvID " & _
                " Where ClaimInv.ClaimHdrID = '" & dt.Rows(intLoop1).Item("_h_RowID") & "' " & _
                " Order by Inv.InvNo "
            ' Settled via Invoices
            strSql &= "             " & Chr(253) & "                " & _
                " Select Inv.InvNo, Sum(ClaimAdjust.AdjustNow) As ClaimAdjusted " & _
                " From ClaimAdjustDtl ClaimAdjust " & _
                " Inner Join InvoiceHdr Inv on Inv.pRowID = ClaimAdjust.InvID " & _
                " Where ClaimAdjust.ClaimHdrID = '" & dt.Rows(intLoop1).Item("_h_RowID") & "' " & _
                " Group by Inv.InvNo " & _
                " Order by Inv.InvNo "
            ds = CommonFxn.GetData(strSql)
            ' --------------------------------------------------------

            ' -- Make Item String --------------------------------------
            strAllValue = ""
            For intLoop2 = 0 To ds.Tables(0).Rows.Count - 1
                strAllValue &= IIf(Trim(strAllValue) = "", "", ", ") & Trim(ds.Tables(0).Rows(intLoop2).Item("CustRefNo"))
            Next
            dt.Rows(intLoop1).Item("Claim_Against_ItemRef") = strAllValue
            ' --------------------------------------------------------

            ' -- Make PO String --------------------------------------
            strAllValue = ""
            For intLoop2 = 0 To ds.Tables(1).Rows.Count - 1
                strValue = Trim(ds.Tables(1).Rows(intLoop2).Item("BuyerPONo"))
                If Trim(strValue) = "" Then strValue = Trim(ds.Tables(1).Rows(intLoop2).Item("IIPONo"))
                If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(ds.Tables(1).Rows(intLoop2).Item("pRowID"), 3)
                If Trim(Trim(ds.Tables(1).Rows(intLoop2).Item("RevisionNumber"))) = "" Then strValue &= " Rev. " & Trim(ds.Tables(1).Rows(intLoop2).Item("RevisionNumber"))
                If InStr(strAllValue, strValue) < 1 Then
                    strAllValue &= IIf(Trim(strAllValue) = "", "", ", ") & strValue
                End If
            Next
            dt.Rows(intLoop1).Item("Claim_Against_POs") = strAllValue
            ' --------------------------------------------------------

            ' -- Make Invoice String ---------------------------------
            strAllValue = ""
            For intLoop2 = 0 To ds.Tables(2).Rows.Count - 1
                strAllValue &= IIf(Trim(strAllValue) = "", "", ", ") & Trim(ds.Tables(2).Rows(intLoop2).Item("InvNo"))
            Next
            dt.Rows(intLoop1).Item("Claim_Against_Invoices") = strAllValue
            ' --------------------------------------------------------

            ' -- Make Settled via Invoices String --------------------
            strAllValue = "" : dblAmount = 0
            For intLoop2 = 0 To ds.Tables(3).Rows.Count - 1
                strAllValue &= IIf(Trim(strAllValue) = "", "", ", ") & Trim(ds.Tables(3).Rows(intLoop2).Item("InvNo"))
                dblAmount += Trim(ds.Tables(3).Rows(intLoop2).Item("ClaimAdjusted"))
            Next
            dt.Rows(intLoop1).Item("Settled_via_Invoices") = strAllValue
            dt.Rows(intLoop1).Item("Amount_Adjusted_via_Invoice_Receipts") = dblAmount
            ' --------------------------------------------------------
            dt.Rows(intLoop1).Item("Balance_to_Settle") = dt.Rows(intLoop1).Item("Total_Claim_Amount") - dblAmount _
                - dt.Rows(intLoop1).Item("Cheque_Amount") - dt.Rows(intLoop1).Item("Settled_via_Credit_Note")
        Next

        GenerateClaimListing = dt
    End Function
#End Region

#Region " 022C - Generate - Commission Listing "
    Public Function GenerateCommissionListing() As DataTable
        Dim strSql, strValue As String

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Pre_Pack_Qty'").Length > 0 Then
            strValue &= " ISNULL ((SELECT DISTINCT TOP 1 ((case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 0 ELSE b.qty end)/ (case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 1 ELSE b.PPKQty end)) FROM POHdr A,POItemHdr B WHERE a.pRowID =b.POID  AND a.pRowID IN (BOhdr.POHdrID)),0) as Pre_Pack_Qty, "
        Else
            strValue &= "0 As Pre_Pack_Qty, "
        End If

        strReportName = "Commission Listing"

        strSql = " Select InvoiceHdr.pRowID As _h_pRowID, ISNULL(Cust.DisplayName,'') as Customer_, " & _
             " /*ISNULL ((SELECT DISTINCT TOP 1 ((case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 0 ELSE b.qty end)/ (case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 1 ELSE b.PPKQty end)) FROM POHdr A,POItemHdr B WHERE a.pRowID =b.POID  AND a.BuyerPONo IN (BOhdr.BuyerPoNo)),0) Pre_Pack_Qty,*/" & _
            " ISNULL(Ven.DisplayName,'') as Vendor_, ISNULL(lrST.UserName,'') as LR_, " & _
            " isnull(DNRcptHdr.TaxAmount,0) TaxAmount,isnull(DNRcptHdr.NetAmount,0) NetAmount , " & _
            " InvoiceHdr.InvNo As Invoice_Number, InvoiceHdr.InvDt  As Invoice_Date, " & _
            " VesselAWBDtl.AWBNO AS AWB_No, VesselAWBDtl.AWBDate As AWB_Date, VesselHeader.ActETD As Sailed_out, " & _
            " ISNULL(InvoiceHdr.vInvoiceValue, 0) As Invoice_Value, " & _
            " " & _
            " IC_Sr_No = (CASE cust.ICNumber WHEN 2 then ISNULL(InvoiceHdr.ICSeqNo1,0) WHEN 7 THEN '' ELSE ISNULL(InvoiceHdr.ICSeqNo,0) END), " & _
            " IC_No = (CASE WHEN ISNULL(InvoiceHdr.ICNo,'') <> '' OR ISNULL(cust.ICNumber,0) = 7 THEN ISNULL(InvoiceHdr.ICNo,'') " & _
            "               ELSE dbo.GetInvoiceICNo( cust.ICFormat, cust.ICNumber, InvoiceHdr.ICSeqNo, InvoiceHdr.ICSeqNo1,  InvoiceHdr.ICNo,'" & Replace(Trim(CommonFxn.Company.Company.Item("CompanyAbbrv")), "'", "''") & "', Zone.Abbrv, Right(Datepart(yy,InvoiceHdr.InvDt),2)," & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~64")) & ") " & _
            "           END ), " & _
            " InvoiceHdr.CommissionDt As Commission_Note_Date, InvoiceHdr.FCRNo As FCR_No, InvoiceHdr.FCRDate as FCR_Date, InvoiceHdr.PaymentDueDt As Payment_Due_Date, " & _
            " DateDiff( day, InvoiceHdr.PaymentDueDt, getdate()) As No_of_Days_Overdue, " & _
            " InvoiceHdr.DocSentDt As Document_Sent_Date, InvoiceHdr.DocRcptDt  As Document_Receiving_Date, " & _
            " InvoiceHdr.PayDt As Payment_Receipt_Date, ISNULL(InvoiceHdr.vPaid,0) As Payment_Receipt_Amount, " & _
            " Claims_Adjusted = ISNULL((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = InvoiceHdr.pRowID), 0), " & _
            " ISNULL(InvoiceHdr.vInvoiceValue, 0) - ISNULL(InvoiceHdr.vPaid,0) - ISNULL((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = InvoiceHdr.pRowID), 0) As Balance_to_Receive, " & _
            " POStat.Amount As Purchase_Order_Value, ISNULL(BOhdr.BuyerPoNo,'') + (CASE ISNULL(BOhdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(BOhdr.RevisionNumber,'') END) As Buyer_PO_No," & _
            " ISNULL(AssoAddShip.DisplayName,'') as Ship_To, " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(gdPOCategory.MainDescr,'') As PO_Category," & _
            " ISNULL(GenPortD.MainDescr, '') As Port_of_Discharge, " & _
            " Customer_Country=(                                    " & _
            "        Select GenCountry.MainDescr               " & _
            "		From AssoAddress aAddr                          " & _
            "		Left Join Genmst GenCountry on GenCountry.pGenRowID=aAddr.CountryID  " & _
            "			and GenCountry.GenID='185'                  " & _
            "		Where aAddr.AssoID = BOHdr.CustomerID And aAddr.AddrType = '01' " & _
            "		            ),                                               " & _
            " PO_Currency=Case ISnull(CurPO.Abbrv,'') when '' then ISnull(CurPO.MainDescr,'') else ISnull(CurPO.Abbrv,'') end, " & _
            " Invoice_Currency=Case ISnull(CurInv.Abbrv,'') when '' then ISnull(CurInv.MainDescr,'') else ISnull(CurInv.Abbrv,'') end, " & _
            " InvItem.NetValue as Net_Value, InvItem.NetInvoiceValue as Net_Invoice_Value, InvItem.NetFOBValue as Net_FOB_Value, " & _
            " InvoiceHDr.vDiscount As Discount_ " & _
            " From InvoiceHdr " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = InvoiceHdr.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = InvoiceHdr.VendorID " & _
            " Inner Join GenMSt GenP On GenP.pGenRowID = InvoiceHdr.PaymentID " & _
            " Left Join SubTeamHeader lrST on lrST.pRowID = InvoiceHdr.LRID " & _
            " Inner Join VesselAWBDtl On VesselAWBDtl.pRowID = InvoiceHdr.AWBNO " & _
            " Inner Join VesselHeader On VesselHeader.pRowID = VesselAWBDtl.VesselHdrID " & _
            " Inner Join InvoicePODtl InvItem  On InvItem.InvHdrID = InvoiceHdr.pRowID " & _
            " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.PoItemHdrID  " & _
            " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID  " & _
            " Inner Join POStat On POStat.POID = BOHdr.pRowID  " & _
            " Left join AssoAddress CustZ on CustZ.AddrType='01' And CustZ.AssoID = Cust.pRowID " & _
            " Left join GenMst Zone on Zone.GenID = '205' And CustZ.ZoneID = Zone.pGenRowID " & _
            " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = BOHdr.ShipTo " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID =  BOHdr.POLevelID " & _
            " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID = BOHdr.POCatgID " & _
            " Left join GenMst GenPortD On GenPortD.pGenRowID = BOSet.PortOfDischargeID " & _
            " Left Join Genmst CurPO on CurPo.pGenRowID=BoHdr.CurrencyID and CurPO.Genid='180' " & _
            " Left Join Genmst CurInv on CurInv.pGenRowID=InvoiceHdr.CurrencyID and CurInv.Genid='180' " & _
            " LEFT JOIN DNRcptHdr on DNRcptHdr.AssoID=AssoAddShip.AssoID " & _
            " Where " & IIf(CommonFxn.GetValidationValue("106") > 0, "Convert(int, InvoiceHdr.POType) in (1,21)", "Convert(int, InvoiceHdr.POType) < 20") & " And InvoiceHdr.AWBNO is not null And VesselHeader.ActETD is not null "

        If ContactType > 0 Then
            strSql &= " And " & IIf(ContactType = 2, "InvoiceHdr.VendorID", "InvoiceHdr.CustomerID") _
                & " = '" & ContactID & "' "
            If Trim(AssoContactID) <> "" Then
                strSql &= " And InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePODtl InvDtl " & _
                    "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                    "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                    "               Where InvDtl.InvHdrID = InvoiceHdr.pRowID " & _
                    "                   And " & IIf(ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                    "                               = '" & Trim(AssoContactID) & "' ) "
            End If
        End If

        ' -- Selection Criteria ----------------------------------
        ' Period
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1        ' Date of Invoice
                strValue = "InvoiceHdr.InvDt"
            Case 11          ' Date of AWB
                strValue = "VesselAWBDtl.AWBDate"
            Case 12          ' Date of AWB
                strValue = "VesselHeader.ActETD"
            Case 19         ' Commission Note Date
                strValue = "InvoiceHdr.CommissionDt"
            Case 21         ' FCR Date
                strValue = "InvoiceHdr.FCRDate"
            Case 22         ' Payment Due
                strValue = "InvoiceHdr.PaymentDueDt"
            Case 23         ' Doc Sent Due
                strValue = "InvoiceHdr.DocSentDt"
            Case 24         ' Confirm Rec Date
                strValue = "InvoiceHdr.DocRcptDt"
            Case 25         ' Payment Receipt Date
                strValue = "InvoiceHdr.PayDt"
            Case Else       ' ALL
                ' DO Nothing
        End Select
        If Trim(strValue) <> "" Then
            strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""
        End If

        'Status
        If Trim(arrParamString(25)) <> "" And arrParamString(25) <> "4" Then
            Select Case Val(arrParamString(25))
                Case 0        ' Payment Not Received
                    strSql &= " And InvoiceHdr.PayDt is null "
                Case 1        ' FCR Not Define
                    strSql &= " And InvoiceHdr.FCRDate is null "
                Case 2        ' Docs Sent Date
                    strSql &= " And InvoiceHdr.DocSentDt is null "
                Case 3        ' Docs Not Recipt
                    strSql &= " And InvoiceHdr.DocRcptDt is null "
                Case 18       ' Commission Note Pending
                    strSql &= " And InvoiceHdr.CommissionDt is null "
                Case 19       ' Commission Note Raised
                    strSql &= " And InvoiceHdr.CommissionDt is not null "
                Case Else        'All
            End Select
        End If

        ' Comments
        Select Case Val(arrParamString(26))
            Case 1        ' Have comments unread
                strSql &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '68' And c1.ContextID = InvoiceHdr.pRowID " & _
                    "                       /* Comment Not Read by User */ " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '68' And c1.ContextID = InvoiceHdr.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select

        'Search
        strSql &= FrontObject.GetMultiSelectionHelp("InvoiceHdr.CustomerID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("InvoiceHdr.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("BoHdr.POCatgID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("InvoiceHdr.LRID", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("InvoiceHdr.CurrencyID", Trim(arrParamString(85)))
        Dim strItem As String
        strItem = Trim(arrParamString(43))

        'Search On Combo
        strValue = Trim(arrParamString(43))
        If Trim(strValue) <> "" Then
            Select Case Val(arrParamString(27))
                Case 0                          'Customer
                    strSql &= " and Cust.DisplayName like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                Case 1                         'Vendor 
                    strSql &= " and Ven.DisplayName like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                Case 2                         'Inv No
                    strSql &= " and InvoiceHdr.InvNo like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                Case 3                         'AWB No
                    strSql &= " and VesselAWBDtl.AWBNO like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                Case 4                        ' Purchase Order
                    strSql &= " And InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                         " Inner Join POItemHdr ItemHdr On ItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                         " Inner Join POHdr POHdr On POHdr.pRowID = ItemHdr.POID " & _
                         " Where InvDtl.InvHdrID = InvoiceHdr.pRowID " & _
                         "       And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         "           Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         "           Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         "           Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         "           Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                         "           ) " & _
                         "       ) "
                Case 5                          ' Item
                    strSql &= " and InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                        " Inner Join POItemHdr POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID " & _
                        " Left Join ItemMst ItemMst On ItemMst.pRowID = POItemHdr.ItemID  " & _
                        " Where InvDtl.InvHdrID = InvoiceHdr.pRowID " & _
                        "       And (ItemMst.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or ItemMst.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "           Or ItemMst.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           ) " & _
                        "       ) "
            End Select
        End If
        strSql &= " Order By InvoiceHdr.pRowID, BOhdr.pRowID Asc "
        ' --------------------------------------------------------
        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        GenerateCommissionListing = ds.Tables(0)
    End Function
#End Region

#Region " DN01 - Generate - Debit Note Listing "
    Public Function DebitNoteListingDN01() As DataTable
        Dim strSql, strValue As String
        Dim bShowPOItemDetails As Boolean
        Dim TaxStatus As Boolean = False

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Pre_Pack_Qty'").Length > 0 Then
            strValue &= " ISNULL ((SELECT DISTINCT TOP 1 ((case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 0 ELSE b.qty end)/ (case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 1 ELSE b.PPKQty end)) FROM POHdr A,POItemHdr B WHERE a.pRowID =b.POID  AND a.pRowID IN (PODtl.POHdrID)),0) as Pre_Pack_Qty, "
        Else
            strValue &= "0 As Pre_Pack_Qty, "
        End If

        ' TaxStatus = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        strReportName = "Debit Note Listing"

        bShowPOItemDetails = dtUserColumnName.Select("FieldName like 'Buyer_PONo%' Or FieldName like 'Buyer_PODate%' " _
            & " Or FieldName like 'PO_Container%' Or FieldName like 'Buyer_Port%' " _
            & " Or FieldName like 'Customer_Item_Reference%' Or FieldName like '_h_PO_Amount%' " _
            & " Or FieldName like 'PO_Item_Invoice_Amount%' Or FieldName like 'PO_Item_Commission_Amount_as_per_Invoice%' " _
            & " Or FieldName like 'PO_Item_Computed_Commission_Amount%'").Length > 0 '' Val(arrParamString(61)) > 0

        '-------------------------------------------------------------------------------
        ' '" isnull( (SELECT (case when (B.qty=0 OR b.Qty IS null) THEN 0 ELSE b.Qty end)/(case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 1 ELSE b.PPKQty end)  FROM POHdr A,POItemHdr B WHERE a.pRowID =b.POID  AND a.BuyerPONo IN (PODtl.Buyer_PONo)),0) Pre_Pack_Qty, " & _
        strSql = " Select " & strValue & "DNHdr.pRowID As Temporary_Debit_Note_No, DNHdr.DNNo As Debit_Note_No,  " & _
           " /*ISNULL ((SELECT DISTINCT TOP 1 ((case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 0 ELSE b.qty end)/ (case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 1 ELSE b.PPKQty end)) FROM POHdr A,POItemHdr B WHERE a.pRowID =b.POID  AND a.pRowID IN (PODtl.POHdrID)),0) Pre_Pack_Qty,*/" & _
                    " DNHdr.DNRefNo As Debit_Note_Reference_No, DNHdr.Status As _h_Status, " & _
            " Status = (Case DNHdr.Status When 65 Then 'Close' When 50 Then 'Cancelled' When 20 Then 'On Hold' Else 'Open' End), " & _
            " DNHdr.DNDt As Debit_Note_Date, ISNULL(DNHdr.DNDueDt,DNHdr.DNDt) As Debit_Note_Due_Date, " & _
            " Asso.DisplayName + ' ('+ sys.SubDescr +')' As Raised_To, " & _
            " ISNULL(GenDept.MainDescr,'') as Department_, ISNULL(AssoBuy.DisplayName,'') as Contact_, " & _
            " _h_CurrAbbrv =  (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
            " _h_CurrAbbrvInv =  (Case ISNULL(gdInvCurr.Abbrv,'') When '' Then ISNULL(gdInvCurr.MainDescr,'') Else ISNULL(gdInvCurr.Abbrv,'') End), " & _
            " DNHdr.DNAmount AS _h_Total_Debit_Note_Amount,isnull( dnhdr.TaxAmount,0) TaxAmount,isnull(dnhdr.NetAmount,0) NetAmount , " & _
            " DNHdr.DNRemarks As Debit_Note_Remarks, " & _
            " " & _
            " Party_ = ISNULL(AH.DisplayName,'') + (Case When dn.AssoId2 is null Then '' Else (Case Convert(int,DNHdr.AssociateTypeID) When 2 Then ' (Customer)' Else ' (Vendor)' End) End), " & _
            " /*Invoice_Amount = (Case ISNULL(gdInvCurr.Abbrv,'') When '' Then ISNULL(gdInvCurr.MainDescr,'') Else ISNULL(gdInvCurr.Abbrv,'') End) +' '+ lTrim(Str(ISNULL(dn.InvAmount,0),12,2)),*/" & _
             " Invoice_Amount = ISNULL(dn.InvAmount,0), " & _
            " Commission_Amount_as_per_Invoice = (Case ISNULL(gdInvCurr.Abbrv,'') When '' Then ISNULL(gdInvCurr.MainDescr,'') Else ISNULL(gdInvCurr.Abbrv,'') End) +' '+ lTrim(Str(ISNULL(dn.CommissionAmount,0),12,2)), " & _
            " ISNULL(DNDtl.CalcDNAmount,0) AS _h_Computed_Commission_Amount, ISNULL(DNDtl.DNAmount,0) AS _h_Billed_Amount, " & _
            " _h_AgentCommissionValue = ISNULL(PODtl.CommissionAgentValue,0) * (Case When ISNULL(DNDtl.CurrConv,1) > 0 Then ISNULL(DNDtl.CurrConv,1) Else 1 End), " & _
            " _h_AgentReceivedAmount = ISNULL(iHdr.vPaid,0) * (Case When ISNULL(DNDtl.CurrConv,1) > 0 Then ISNULL(DNDtl.CurrConv,1) Else 1 End), " & _
            " " & _
            " _h_Received_Amount = ISNULL((Select SUM( (DNRcptDtl.RcptAmount+DNRcptDtl.WaivedAmount) / (Case When DNRcptDtl.CurrConv > 0 Then DNRcptDtl.CurrConv Else 1 End) ) " & _
            "            From DNRcptDtl " & _
            "            Inner Join DNRcptHdr on DNRcptHdr.pRowID = DNRcptDtl.RcptHdrID And DNRcptHdr.Status <> 50 " & _
            "            Where DNRcptDtl.DNDtlID = DNDtl.pRowID),0), " & _
            " Claims_Settled = ISNULL((Select Sum(cDtl.AdjustNow) From ClaimBHAdjustDtl cDtl Where cDtl.DNDtlID = DNDtl.pRowID), 0), " & _
            " " & _
            " ISNULL(iHdr.InvNo,'') As Invoice_Number, iHdr.InvDt As Date_of_Invoice, iHdr.TotalCBM As InvoiceCBM, " & _
            " iHdr.GoodRecDt as Goods_Receiving_Date, iHdr.DcoumentRecDt as Document_Receiving_Date, iHdr.ETD As Invoice_ETD, " & _
            " ISNULL(umLR.UserName,'') As L_R, " & _
            " " & _
            " Vessel = (CASE WHEN ISNULL(iHdr.InvVesselDescr, '') <> '' THEN ISNULL(iHdr.InvVesselDescr, '') ELSE ISNULL(VH.VesselDescr,'') END), " & _
            "   VH.ETD As Vessel_ETD, VH.ETA As Vessel_ETA, VH.ActETD As Vessel_Sailed_out, VH.ActETA As Vessel_In_store, " & _
            " BL_AWB_No = (CASE WHEN ISNULL(iHdr.InvAWBNo, '') <> '' THEN ISNULL(iHdr.InvAWBNo, '') " & _
            "       ELSE ISNULL(vAWB.AWBNo,'') + (Case When ISNULL(vAWB.HAWBNo,'') = '' Then '' Else ISNULL(vAWB.HAWBNo,'') End) END), " & _
            " BL_AWB_Date = (CASE WHEN iHdr.InvAWBDate is not null THEN iHdr.InvAWBDate ELSE vAWB.AWBDate END), " & _
            " Container_No = (CASE WHEN ISNULL(iHdr.InvContainerNo,'') <> '' THEN ISNULL(iHdr.InvContainerNo,'') " & _
            "       ELSE ISNULL((Select Top 1 vContainer.ContainerNo From InvoicePack iPack " & _
            "                       Inner Join VesselContainerCartonsDtl vcCart on vcCart.InvoicePackRowID = iPack.pRowID " & _
            "                       Inner Join VesselContainerDtl vContainer on vContainer.pRowID =  vcCart.VesselContainerRowID " & _
            "                       Where iPack.InvHdrID = iHdr.pRowID),'') " & _
            "       END)," & _
            " " & _
            " iHdr.FCRNo As FCR_No, iHdr.FCRDate As FCR_Date, " & _
            " ISNULL(umRec.UserName,'') As Modified_by, DNHdr.recDt As Modified_on, " & _
            " ISNULL(umAdd.UserName,'') As Created_by, DNHdr.recAddDt As Created_on, " & _
            " DNHdr.pRowID As _h_RowID, DNHdr.AssociateTypeID As _h_AssociateTypeID, DNHdr.AssoID As _h_AssoID, DNHdr.DNRemarks As DebitNote_Remarks, "

        If bShowPOItemDetails Then
            strSql &= " PODtl.Buyer_PONo, PODtl.Buyer_PODate, PODtl.Buyer_Port As Buyer_Port, ISNULL(gdPOContainer.MainDescr,'') As PO_Container, " & _
                 " PODtl.ItemNo As Customer_Item_Reference, PODtl.ItemDescr As ItemDescr , PODtl.ShippedQty As ShippedQty , PODtl.OrderValue As PO_Amount, " & _
                 " ISNULL(PODtl.ShippedValue,0) AS _h_PO_Item_Invoice_Amount, " & _
                 " _h_PO_Item_Commission_Amount_as_per_Invoice = ISNULL((Case When DNHdr.AssociateTypeID > 1 Then PODtl.CommissionVendorValue Else PODtl.CommissionCustomerValue End),0), " & _
                 " _h_PO_Item_Computed_Commission_Amount = ISNULL(ISNULL(DNDtl.CurrConv,1) * (Case When DNHdr.AssociateTypeID > 1 Then PODtl.CommissionVendorValue Else PODtl.CommissionCustomerValue End),0), "
        Else
            strSql &= " '' As Buyer_PONo, CONVERT(datetime,NULL) As Buyer_PODate, '' As Buyer_Port, " & _
                 " '' As Customer_Item_Reference, 0 As PO_Amount, 0 As _h_PO_Item_Invoice_Amount, " & _
                " 0 As _h_PO_Item_Commission_Amount_as_per_Invoice, 0 As _h_PO_Item_Computed_Commission_Amount, "
        End If

        strSql &= " ISNULL(DNDtl.pRowID,'') As _h_DtlID " & _
            " From DNHdr " & _
            " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = DNHdr.AssociateTypeID " & _
            " Inner Join AssoHeader Asso On Asso.pRowID = DNHdr.AssoID " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = DNHdr.AssoContactID " & _
            " Left Join AssoDepartment aDept On aDept.pRowID = DNHdr.DepartmentID " & _
            " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
            " Left Join GenMst gdCurr on gdCurr.pGenRowID = DNHdr.CurrencyID " & _
            " Left Join UserMaster umAdd On umAdd.pUserID = DNHdr.recAddUser " & _
            " Left Join UserMaster umRec On umRec.pUserID = DNHdr.recUser " & _
            " " & _
            " Left Join DNDtl on DNDtl.DNHdrID = DNHdr.pRowID " & _
            " Left Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
            "           And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
            " Left Join InvoiceHdr iHdr on iHdr.pRowID=DNDtl.InvHdrID " & _
            " Left Join VesselAwbDtl vAWB on Vawb.pRowID=iHdr.AwbNo " & _
            " Left Join VesselHeader VH on VH.pRowID=Vawb.VesselHdrID " & _
            " Left Join AssoHeader AH on AH.pRowID=dn.AssoId2 " & _
            " Left Join SubTeamHeader umLR on umLR.pRowID=iHdr.LRID " & _
            " Left Join GenMst gdInvCurr on gdInvCurr.pGenRowID=dn.CurrencyID "
        ' Beacuse If Buyer Column Not Select then Show Error 13May15(DK)
        'If bShowPOItemDetails Then 
        strSql &= " Left Join DNPOItemDtl PODtl on PODtl.InvHdrID = iHdr.pRowID " & _
        " Left Join GenMst gdPOContainer on gdPOContainer.pGenRowID = PODtl.ContainerID "
        'End If

        strSql &= " Where 1=1 "

        If ContactType > 0 Then
            strSql &= " And Convert(int,DNHdr.AssociateTypeID) = " & ContactType & " " & _
                " And DNHdr.AssoID = '" & ContactID & "' "
            If Trim(AssoContactID) <> "" Then strSql &= " And DNHdr.AssoContactID = '" & Trim(AssoContactID) & "' "
        End If
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        strValue = ""
        If InStr("__1__2__98__99__", "_" & Format(Val(arrParamString(24)), "0") & "_") > 0 Then
            ' 1 - Debit Note Date; 2 - Debit Note Due Date; 98 - Date of Modified; 99 - Date of Creation
            strValue = IIf(Val(arrParamString(24)) = 99, "DNHdr.recAddDt", IIf(Val(arrParamString(24)) = 98, "DNHdr.recDt", IIf(Val(arrParamString(24)) = 2, "ISNULL(DNHdr.DNDueDt,DNHdr.DNDt)", "DNHdr.DNDt")))

        ElseIf Val(arrParamString(24)) > 10 And Val(arrParamString(24)) < 40 Then
            If Val(arrParamString(24)) > 30 Then            ' 32 - FCR Date; 33 - Payment Due Date; 34 - Document Sent Date; 35 - Document Receiving Date; 36 - Payment Date
                strValue = IIf(Val(arrParamString(24)) = 36, "iHdr.PayDt", IIf(Val(arrParamString(24)) = 35, "iHdr.DocRcptDt", IIf(Val(arrParamString(24)) = 34, "iHdr.DocSentDt", IIf(Val(arrParamString(33)) = 33, "iHdr.PaymentDueDt", "iHdr.FCRDate"))))
            ElseIf Val(arrParamString(24)) > 20 Then        ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In-store; 25 - AWB/BL Date
                strValue = IIf(Val(arrParamString(24)) = 25, "vAWB.AwbDate", IIf(Val(arrParamString(24)) = 24, "VH.ActETA", IIf(Val(arrParamString(24)) = 23, "VH.ActETD", IIf(Val(arrParamString(24)) = 22, "VH.ETA", "VH.ActETD"))))
            Else                                            ' 11 - Date of Invoice; 12 - Date of Good Received; 13 - Date of Document Received; 14 - Ex-factory Date
                strValue = IIf(Val(arrParamString(24)) = 14, "iHdr.ExFactoryDt", IIf(Val(arrParamString(24)) = 13, "iHdr.DcoumentRecDt", IIf(Val(arrParamString(24)) = 12, "iHdr.GoodRecDt", "iHdr.InvDt")))
            End If
        Else       ' ALL
            ' DO Nothing
        End If
        If Trim(strValue) <> "" Then
            strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        End If
        ' -- End - Period ----------------------------------------

        ' -- Status ----------------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open or 20 - On Hold
                strSql &= " And DNHdr.Status in (0,20) "

            Case 20                  ' 20 - Hold
                strSql &= " And DNHdr.Status = 20 "

            Case 50                  ' 50 - Cancelled
                strSql &= " And DNHdr.Status = 50 "

            Case 65                  ' 65 - Closed
                strSql &= " And DNHdr.Status = 65 "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Status ----------------------------------------

        ' -- Search ----------------------------------------------
        strValue = Trim(arrParamString(47))
        If Trim(strValue) <> "" Then
            strSql &= " And ( DNHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or DNHdr.pRowID Like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                " Or ISNULL(DNHdr.DNNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(DNHdr.DNRefNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(DNHdr.DNRemarks,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(Asso.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(sys.SubDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(GenDept.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(AssoBuy.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdCurr.Abbrv,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdCurr.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(umRec.UserName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " ) "
        End If
        ' -- End - Search ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Customer; Buyer; Department; Customer Country

        strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoID", Trim(arrParamString(81)), "Convert(int,DNHdr.AssociateTypeID) = 1 ##WHERE##")
        strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoContactID", Trim(arrParamString(83)), "Convert(int,DNHdr.AssociateTypeID) = 1 ##WHERE##")
        strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.DepartmentID", Trim(arrParamString(84)), "Convert(int,DNHdr.AssociateTypeID) = 1 ##WHERE##")
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "Convert(int,DNHdr.AssociateTypeID) = 1 And DNHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = DNHdr.AssoID And aAddr.AddrType = '01' ##WHERE## )")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoID", Trim(arrParamString(82)), "Convert(int,DNHdr.AssociateTypeID) = 2 ##WHERE##")
        strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoContactID", Trim(arrParamString(86)), "Convert(int,DNHdr.AssociateTypeID) = 2 ##WHERE##")
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "Convert(int,DNHdr.AssociateTypeID) = 2 And DNHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = DNHdr.AssoID And aAddr.AddrType = '01' ##WHERE## )")
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "Convert(int,DNHdr.AssociateTypeID) = 2 And DNHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = DNHdr.AssoID And aAddr.AddrType = '01' ##WHERE## )")

        strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.CurrencyID", Trim(arrParamString(89)))
        ' -- End - Selection Criteria ----------------------------
        ' ==============================================================================================

        strSql = "Select " & _
          " Total_Debit_Note_Amount = Ltrim(Str(tbl._h_Total_Debit_Note_Amount,12,2)), " & _
             " /* Tax_Amount = tbl._h_CurrAbbrv +' '+ Ltrim(Str(tbl.TaxAmount ,12,2)),*/" & _
              " /* Net_Amount = tbl._h_CurrAbbrv +' '+convert(varchar(100), (isnull(tbl._h_Total_Debit_Note_Amount,0)+ isnull(tbl.TaxAmount,0))),*/" & _
                " Tax_Amount = Ltrim(Rtrim(Str(tbl.TaxAmount ,12,2))),   " & _
               "Net_Amount = convert(varchar(100), (isnull(tbl._h_Total_Debit_Note_Amount,0)+ isnull(tbl.TaxAmount,0)))," & _
            " Computed_Commission_Amount = tbl._h_CurrAbbrv +' '+ Ltrim(Str(tbl._h_Computed_Commission_Amount,12,2)), " & _
            " Billed_Amount = tbl._h_CurrAbbrv +' '+ Ltrim(Str(tbl._h_Billed_Amount,12,2)), " & _
            " Received_Amount = tbl._h_CurrAbbrv +' '+ Ltrim(Str(tbl._h_Received_Amount,12,2)), " & _
            " PO_Item_Invoice_Amount = tbl._h_CurrAbbrvInv +' '+ Ltrim(Str(tbl._h_PO_Item_Invoice_Amount,12,2)), " & _
            " PO_Item_Commission_Amount_as_per_Invoice = tbl._h_CurrAbbrvInv +' '+ Ltrim(Str(tbl._h_PO_Item_Commission_Amount_as_per_Invoice,12,2)), " & _
            " PO_Item_Computed_Commission_Amount = tbl._h_CurrAbbrv +' '+ Ltrim(Str(tbl._h_PO_Item_Computed_Commission_Amount,12,2)), " & _
            " AgentCommissionValue = tbl._h_CurrAbbrv +' '+ Ltrim(Str(tbl._h_AgentCommissionValue,12,2)), " & _
            " AgentReceivedAmount = tbl._h_CurrAbbrv +' '+ Ltrim(Str(tbl._h_AgentReceivedAmount,12,2)), " & _
            " TotalCommissionValue = tbl._h_CurrAbbrv +' '+ Ltrim(Str(tbl._h_Billed_Amount + tbl._h_AgentCommissionValue,12,2)), " & _
            " TotalCommissionReceived = tbl._h_CurrAbbrv +' '+ Ltrim(Str(tbl._h_Received_Amount + tbl._h_AgentReceivedAmount,12,2)), " & _
            " Currency = tbl._h_CurrAbbrv, " & _
            " tbl.* " & _
            " FROM (" & strSql & ") tbl Where 1=1 "
        If Val(arrParamString(27)) > 0 Then     ' Payment Status
            Select Case Val(arrParamString(27))
                Case 1                  ' 1 - Payment Not Received
                    strSql &= " And (tbl._h_Received_Amount <= 0 And tbl._h_Received_Amount + tbl.Claims_Settled < tbl._h_Billed_Amount And tbl._h_Status < 50) "
                Case 2                  ' 2 - Part Payment Received
                    strSql &= " And (tbl._h_Received_Amount > 0 And tbl._h_Received_Amount + tbl.Claims_Settled < tbl._h_Billed_Amount And tbl._h_Status < 50)"
                Case 3                  ' 3 - Short Payment Received
                    strSql &= " And (tbl._h_Received_Amount > 0 And tbl._h_Received_Amount + tbl.Claims_Settled < tbl._h_Billed_Amount And tbl._h_Status >= 50)"
                Case 7                  ' 7 - Claims Settled
                    strSql &= " And (tbl.Claims_Settled > 0)"
                Case 9                  ' 9 - Full Payment Received
                    strSql &= " And (tbl._h_Received_Amount + tbl.Claims_Settled >= tbl._h_Billed_Amount OR (tbl._h_Received_Amount + tbl.Claims_Settled >= 0 And tbl._h_Status >= 50) )"
            End Select
        End If
        strSql &= " Order By tbl._h_RowID Desc"
        ds = CommonFxn.GetData(strSql)
        ' =====================================================================================================

        DebitNoteListingDN01 = ds.Tables(0)
    End Function
#End Region

End Class
