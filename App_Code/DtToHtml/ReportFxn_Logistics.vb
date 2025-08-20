Partial Public Class ReportFxn

#Region " 021 - Generate - Invoice Listing "
    Public Function InvoiceListing021() As DataTable
        Dim strSql, strValue As String
        Dim dtRep As DataTable
        strReportName = "Invoice Listing"

        IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

        strValue = ""

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='No_of_Extensions'").Length > 0 Then
            strValue &= " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = BOSet.pRowID) As No_of_Extensions, "
        Else
            strValue &= "0 As No_of_Extensions, "
        End If

        If dtUserColumnName.Select("FieldName='Reason_for_Extension'").Length > 0 Then
            strValue &= " ISNULL((Select Top 1 DlyExtn.ExtnRemarks From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = BOSet.pRowID And DlyExtn.ExtnRemarks <> '' Order by pRowID Desc),'') As Reason_for_Extension, "
        Else
            strValue &= "0 As Reason_for_Extension, "
        End If

        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
            "                   Where ( (c1.ContextType = '66' And c1.ContextID = Inv.pRowID) ) " & _
            "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
            "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
            "       )) " & _
            " + ' of ' + " & _
            " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
            "                   Where ( (c1.ContextType = '66' And c1.ContextID = Inv.pRowID) ) " & _
            "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If

        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
            "                           Where (e1.ContextType = '66' And e1.ContextID = Inv.pRowID) " & _
            "                   )) + ' Enclosure(s)' as Enclosures_ ,"
        Else
            strValue &= "0 As Enclosures_, "
        End If

        ' ==============================================================================================

        strSql = " Select Inv.pRowID as _H_pRowID, Inv.InvNo as Invoice_No, Inv.InvDt as Invoice_Date, InvItem.pRowID as _H_DtlID, " & _
            " Inv.GoodRecDt as Goods_Receiving_Date, Inv.DcoumentRecDt as Document_Receiving_Date, Inv.ETD, " & _
            " Status = (Case When vsl.ActETD is not null Then 'Sailed-out' " & _
            "               When vsl.ActETD is null And Inv.AWBNo is not null Then 'Loaded' " & _
            "               Else (Case Inv.Status When '50' Then 'Cancel' When '20' Then 'Ready' Else 'In-progress' End) " & _
            "           End), " & _
            " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(AssoCmp.DisplayName,'') As Company_Name, " & _
            " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(GenSeason.MainDescr,'') As Season_, " & _
            " " & _
            " IC_Sr_No = (CASE cust.ICNumber WHEN 2 then ISNULL(Inv.ICSeqNo1,0) WHEN 7 THEN '' ELSE ISNULL(Inv.ICSeqNo,0) END), " & _
            " IC_No = (CASE WHEN ISNULL(Inv.ICNo,'') <> '' OR ISNULL(cust.ICNumber,0) = 7 THEN ISNULL(Inv.ICNo,'') " & _
            "               ELSE dbo.GetInvoiceICNo( cust.ICFormat, cust.ICNumber, Inv.ICSeqNo, Inv.ICSeqNo1,  Inv.ICNo,'" & Replace(Trim(CommonFxn.Company.Company.Item("CompanyAbbrv")), "'", "''") & "', Zone.Abbrv, Right(Datepart(yy,Inv.InvDt),2)," & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~64")) & ") " & _
            "           END ), " & _
            " " & _
            " ISNULL(AssoAddShip.DisplayName,'') as Ship_To, ISNULL(AssoAddBill.DisplayName,'') as Bill_To, " & _
            " ISNULL(gd.MainDescr, '') Ship_Via, " & _
            " IsNulL(GenL.MainDescr,'') As Port_of_Loading, " & _
            " IsNulL(GenD.MainDescr,'') As Port_of_Discharge, " & _
            " IsNulL(Inv.FinalDestinaton,'') As Final_Destinaton, " & _
            " IsNulL(Inv.PreCarrigeBy,'') As Pre_Carrige_by, IsNulL(Inv.PlaceReceipt,'') As Place_of_Receipt, " & _
            " ISNULL(lrST.UserName,'') as L_R," & _
            " ISNULL(BOSet.Qty,0) As Order_Quantity, InvItem.ShippedQty as Shipped_Quantity, " & _
            " Currency = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
            " ISNULL(InvItem.Price,0) As Price_Per_Unit, " & _
            " InvItem.DiscountPer as Discount_Percentage, " & _
            " InvItem.DiscountAmt as Discount_Amount, InvItem.NetPrice as Net_Price, " & _
            " InvItem.NetValue as Net_Value, InvItem.NetInvoiceValue as Net_Invoice_Value, InvItem.NetFOBValue as Net_FOB_Value, " & _
            " BOHdr.pRowID As PO_ID, ISNULL(BOHdr.BuyerPONo,'') + (CASE ISNULL(BOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(BOHdr.RevisionNumber,'') END) AS Buyer_PO_No, " & _
            " ISNULL(BOHdr.FileNumber,'') AS FileNumber, ISNULL(BOHdr.IIPONo,'') AS Temporary_PO_No, " & _
            " ISNULL(BOHdr.DeptID,'') AS Buyer_DeptID,  ISNULL(gdDept.MainDescr,'') AS Buyer_Dept, " & _
            " ISNULL(shMR.UserName,'') as M_R_, InvItem.MRApproval as MR_Approval, " & _
            " ISNULL(SetItem.ItemNo,'') As Item_No, ISNULL(SetItem.ItemDescr,'') As Item_Description, ISNULL(BOSet.ItemSet,'') As Item_Set_Description, " & _
            " ISNULL(gdQuota.MainDescr,'') AS Quota_Category, ISNULL(gdComposition.MainDescr,'') as Composition, " & _
            " ISNULL(BOSet.CustomerItemRef,'') As Customer_Item_Reference, " & _
            " ISNULL(BOSet.CustomerItemRef2,'') As Customer_Article_No, " & _
            " ISNULL(BOSet.VendorItemRef,'') As Vendor_Item_Reference,  ISNULL(BOSet.UPCNo,'') As UPC_No, " & _
            " ISNULL(BOSet.CustomerItemDescr,'') As Customer_Item_Description, " & _
            " BOSet.DeliveryDt as Delivery_Date, BOSet.ConfirmDelDt AS Confirm_Delivery_Date, " & _
            " ISNULL(BOSet.ShipTargetDt,BOSet.ConfirmDelDt) As Shipment_Target_Date, " & _
            " BOSet.ExFactory as Ex_Factory_Date, BOSet.ExtendedDt As Extended_Date, " & _
            " ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt) as Latest_Delivery_Date, " & _
            " ISNULL(BOSet.ETD,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt)) As ETD_as_per_PO," & _
            " inv.ExFactoryDt as Inv_Ex_Factory_Date," & _
            " PO_Status = (Case " & _
            "           When (BOHdr.Status = '50' And ISNULL(BOSet.Status,0) <> 65) Or ISNULL(BOSet.Status,0) = 50 Then 'Cancel' " & _
            "           When (BOHdr.Status = '65' And ISNULL(BOSet.Status,0) <> 50) Or ISNULL(BOSet.Status,0) = 65 Then 'Close' " & _
            "           When (BOHdr.Status = '20' And ISNULL(BOSet.Status,0) in (0,20) ) Or (BOHdr.Status in ('00','20','70') And ISNULL(BOSet.Status,0) = 20) Then 'On Hold' " & _
            "           When (BOHdr.Status = '00' And " & IIf(IsPOApprovalEnabled, "1", "0") & " > 0) Then 'On Hold' " & _
            "           Else 'In-progress' " & _
            "       End), " & _
            " Order_Type = (Case BOHdr.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(GenPrjName.MainDescr,'') as Project_Name, ISNULL(gdPOCategory.MainDescr,'') As PO_Category, " & _
            " " & _
            " POStat.NoOfSKU As Number_of_Items, POStat.Amount As Purchase_Order_Value, " & _
            " Purchase_Order_CBM = (Case When ISNULL(BOHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOHdr.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Weight = (Case When ISNULL(BOHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOHdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(BOHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " (ISNULL(BOSet.Price,0)*ISNULL(BOSet.Qty,0)) As Purchase_Order_Item_Value, " & _
            " Purchase_Order_Item_CBM = (Case When ISNULL(BOSet.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOSet.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Item_Weight = (Case When ISNULL(BOSet.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOSet.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(BOSet.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " Vessel = (CASE WHEN ISNULL(Inv.InvVesselDescr, '') <> '' THEN ISNULL(Inv.InvVesselDescr, '') ELSE ISNULL(vsl.VesselDescr,'') END), " & _
            "   vsl.ETD As Vessel_ETD, vsl.ETA As Vessel_ETA, vsl.ActETD As Vessel_Sailed_out, vsl.ActETA As Vessel_In_store, " & _
            " AWB_No = (CASE WHEN ISNULL(Inv.InvAWBNo, '') <> '' THEN ISNULL(Inv.InvAWBNo, '') " & _
            "       ELSE ISNULL(awb.AWBNo,'') + (Case When ISNULL(awb.HAWBNo,'') = '' Then '' Else ISNULL(awb.HAWBNo,'') End) END), " & _
            " AWB_Date = (CASE WHEN Inv.InvAWBDate is not null THEN Inv.InvAWBDate ELSE awb.AWBDate END), " & _
            " Container_No = (CASE WHEN ISNULL(Inv.InvContainerNo,'') <> '' THEN ISNULL(Inv.InvContainerNo,'') " & _
            "       ELSE ISNULL((Select Top 1 vContainer.ContainerNo From InvoicePack iPack " & _
            "                       Inner Join VesselContainerCartonsDtl vcCart on vcCart.InvoicePackRowID = iPack.pRowID " & _
            "                       Inner Join VesselContainerDtl vContainer on vContainer.pRowID =  vcCart.VesselContainerRowID " & _
            "                       Where iPack.InvHdrID = Inv.pRowID),'') " & _
            "       END)," & _
            " Inv.vGoodsValue As Goods_Value, Inv.vFreight As Freight_Amount, Inv.vInsurance As Insurance_Amount, " & _
            " Inv.vDuty As Duty, Inv.vForwarding As Forwarding_Charges, Inv.vCommission As Commission_Amount, " & _
            " Inv.vDiscount As Discount, Inv.vOtherDdn As Other_Deductions, Inv.vInvoiceValue As Invoice_Value, " & _
            " Inv.FCRNo As FCR_No, Inv.FCRDate As FCR_Date, Inv.PaymentDueDt As Payment_Due_Date, " & _
            " Outstanding_days = (Case When Inv.PaymentDueDt is null Then 0 Else DateDiff(day, Inv.PaymentDueDt, getdate()) End), " & _
            " Inv.DocSentDt As Document_Send_Date, Inv.DocRcptDt As Document_Receipt_date, Inv.vPaid As Amount_Paid, " & _
            " Inv.PayDt AS Date_of_Payment, Inv.CommissionDt AS Date_of_Commission_Note, " & _
            " ISNULL(umAdd.UserName,'') As Created_by, Inv.recAddDt As Created_on, " & _
            " ISNULL(umRec.UserName,'') As Modified_by, Inv.recDt As Modified_on, " & _
            " " & strValue & " " & _
            " ISNULL(gdPOLogStatus.MainDescr,'[Not Selected]') As PO_Log_Status, " & _
            " ISNULL(Inv.POLogStatusChangeID,'') as _H_POLogStatusChangedID, " & _
            " Reason_for_Status_Change = Case when ISNULL(gdStatusReasonChange.Maindescr,'') <> '' Then ISNULL(gdStatusReasonChange.Maindescr,'') " & _
            "                   Else Inv.POLogStatusChangeDescr End, " & _
            " /* DateDiff( day, BOSet.ConfirmDelDt, Vsl.ActEtd) As Delayed_days, */ " & _
            " Delayed_days = (Case When DateDiff(day,BOSet.ConfirmDelDt,Vsl.ActEtd) < 0 Then 0 Else DateDiff(day,BOSet.ConfirmDelDt,Vsl.ActEtd) End), " & _
            " Delayed_days_1 = (Case When DateDiff(day,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt),Vsl.ActEtd) < 0 Then 0 Else DateDiff(day,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt),Vsl.ActEtd) End), " & _
            " Delayed_days_2 = (Case When DateDiff(day,Inv.Etd,Vsl.ActEtd) < 0 Then 0 Else DateDiff(day,Inv.Etd,Vsl.ActEtd) End), " & _
            " Inv.TotalCBM As Total_CBM, " & _
            " BOHdr.vAdditionalCharges ,(SELECT MainDescr from GenMst where pGenRowID =BOHdr.advPayment_ID)advPayment_ID ," & _
            " BOHdr.advPayment_No ,BOHdr.advPayment_Date ,BOHdr.advPayment_Name, ISNULL(Inv.Remarks,'')Remarks, Inv.InvRefNo, BOHdr.BuyerPODt " & _
            " From InvoiceHdr Inv " & _
            " Inner Join InvoicePODtl InvItem  On InvItem.InvHdrID = Inv.pRowID" & _
            " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.PoItemHdrID " & _
            " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
            " Inner Join POStat On POStat.POID = BOHdr.pRowID " & _
            " Left Join SubTeamHeader shMR On shMR.pRowID = BOHdr.MRTeam " & _
            " Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
            " Left join GenMst GenProd On GenProd.pGenRowID = SetItem.ProdID  " & _
            " Left join GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 " & _
            " Left join GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 " & _
            " Left Join GenMst GenSeason On GenSeason.pGenRowID = BOHdr.SeasonID " & _
            " Left Join GenMst gdQuota On gdQuota.pGenRowID = SetItem.QCatgID " & _
            " Left Join GenMst gdComposition On gdComposition.pGenRowID = SetItem.ComposID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = Inv.CustomerID " & _
            " Left join AssoHeader AssoCmp on AssoCmp.pRowId = Inv.CompanyId " & _
            " Left Join SubTeamHeader lrST on lrST.pRowID = Inv.LRID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = Inv.VendorID " & _
            " Left Join GenMst GenL On GenL.pGenRowID = Inv.PortofLoading " & _
            " Left Join GenMst GenD On GenD.pGenRowID = Inv.PortofDischarge " & _
            " Left Join UserMaster um On um.pUserID = Inv.recUser " & _
            " Left Join GenMst GenC On GenC.pGenRowID = Inv.CurrencyID " & _
            " Left join GenMst gd On gd.pGenRowID = Inv.ShipVia " & _
            " Left join GenMst gship On gship.pGenRowID = Inv.ShipTo " & _
            " Left join GenMst gbill On gbill.pGenRowID = Inv.BillTo " & _
            " Left Join UserMaster Addum On Addum.pUserID = Inv.recAddUser " & _
            " Left join AssoAddress CustZ on CustZ.AddrType='01' And CustZ.AssoID = Cust.pRowID " & _
            " Left join GenMst Zone on Zone.GenID = '205' And CustZ.ZoneID = Zone.pGenRowID " & _
            " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = Inv.ShipTo " & _
            " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = Inv.BillTo " & _
            " Left Join VesselAWBDtl awb On awb.pRowID = Inv.AWBNo " & _
            " Left Join VesselHeader vsl On vsl.pRowID = awb.VesselHdrID " & _
            " Left Join UserMaster umRec On umRec.pUserID = Inv.recUser  " & _
            " Left Join UserMaster umAdd On umAdd.pUserID = Inv.recAddUser " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = BOHdr.POLevelID " & _
            " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = BOHdr.ProjectName " & _
            " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID = BOHdr.POCatgID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = BOHdr.DeptID " & _
            " Left Join GenMst gdDept On gdDept.GenID='315' And gdDept.pGEnRowID =AssoDept.DeptID " & _
            " Left Join GenMst gdPOLogStatus On gdPOLogStatus.GenID='370' And gdPOLogStatus.pGEnRowID =Inv.POLogID " & _
            " Left Join GenMst gdStatusReasonChange On gdStatusReasonChange.GenID='375' And gdStatusReasonChange.pGenRowID = Inv.POLogStatusChangeID " & _
            " Where 1=1 "

        strSql &= " And " & POFxn.GetUserInPOTeamCount(, "BOHdr", ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "

        '' -- PO Types --------------------------------------------
        'strSql &= " And Convert(int, Inv.POType) < 50 "
        'If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
        '    strSql &= " And Convert(int, Inv.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        'End If
        '' -- End - PO Types --------------------------------------
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 98, 99           ' 1 - Invoice Date; 2 - Good Receiving Date; 3 - Document Receiving;4-Ex-Factory Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 4, "ExFactoryDt", IIf(Val(arrParamString(24)) = 3, "DcoumentRecDt", IIf(Val(arrParamString(24)) = 2, "GoodRecDt", "InvDt")))))
                strSql &= " And Inv." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, Inv." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 31, 32, 33, 34, 35, 36         ' 31 - Commission Note Date; 32 - FCR Date; 33 - Payment Due Date; 34 - Document Sent Date; 35 - Document Receiving Date; 36 - Payment Date
                strValue = IIf(Val(arrParamString(24)) = 36, "PayDt", IIf(Val(arrParamString(24)) = 35, "DocRcptDt", IIf(Val(arrParamString(24)) = 34, "DocSentDt", IIf(Val(arrParamString(33)) = 33, "PaymentDueDt", IIf(Val(arrParamString(24)) = 32, "FCRDate", "CommissionDt")))))
                strSql &= " And Inv." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, Inv." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 11, 12, 13, 14, 15, 17, 18
                If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(BOSet.ShipTargetDt,BOSet.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    strValue = "ISNULL(BOSet.ETD,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt))"
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    strValue = "ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "BOSet.ExtendedDt"
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "BOSet.ExFactory"
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "BOSet.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "BOSet.DeliveryDt"
                End If

                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 21, 22, 23, 24, 25             ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In-store; 25 - AWB/BL Date
                strValue = IIf(Val(arrParamString(24)) = 25, "awb.AwbDate", IIf(Val(arrParamString(24)) = 24, "vsl.ActETA", IIf(Val(arrParamString(24)) = 23, "vsl.ActETD", IIf(Val(arrParamString(24)) = 22, "vsl.ETA", "vsl.ActETD"))))
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Status ----------------------------------------------
        Select Case Val(arrParamString(25))
            Case 0        ' Open
                strSql &= " And Inv.Status = '00' And Inv.AWBNo is null "
            Case 20        ' Ready
                strSql &= " And Inv.Status = '20' And Inv.AWBNo is null "
            Case 30        ' Cancel
                strSql &= " And Inv.Status = '50' And Inv.AWBNo is null "
            Case 40        ' MR Approval is pending
                strSql &= " And InvItem.MRApproval is null And Inv.AWBNo is null "
            Case 60        ' Loaded
                strSql &= " And vsl.pRowID is not null And vsl.ActETD is null "
            Case 70        ' Sailed-out
                strSql &= " And vsl.ActETD is not null "
            Case 81        ' Commission Note Pending
                If CommonFxn.GetFeature("301041012") Then
                    strSql &= " And Inv.CommissionDt is null and BOHdr.POType not in ('21','26')  "
                Else
                    strSql &= " And Inv.pRowID in (Select dn.InvHdrID From DNInvoiceDtlOutstanding dn " & _
                        " Where dn.InvHdrID = Inv.pRowID And dn.CommissionAmount > 0)  and BOHdr.POType not in ('21','26') "
                End If
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~01")) > 0 Then
                    strSql &= " And Inv.Status = 20 "
                Else : strSql &= " And vsl.ActETD is not null "
                End If
                ' strSql &= " Inv.CommissionDt is null"
            Case 82        ' Commission Note Raised
                strSql &= "  And Inv.CommissionDt is not null"
            Case 83        ' Payment Not Received
                strSql &= " And vsl.ActETD is not null And Inv.PayDt is null"
            Case 84        ' FCR Not Defined
                strSql &= " And vsl.ActETD is not null And Inv.FCRDate is null"
            Case 85        ' Docs Not Sent
                strSql &= " And vsl.ActETD is not null And Inv.DocSentDt is null"
            Case 86        ' DDocs not Received
                strSql &= " And vsl.ActETD is not null And Inv.DocRcptDt is not null"
            Case Else        'All
                ' DO Nothing
        End Select
        ' -- End - Status ----------------------------------------

        ' -- PO Status -------------------------------------------
        Select Case Val(arrParamString(26))
            Case 8                      '00 -Open
                strSql &= " And( Convert(int,BOHdr.Status) in (0,20,70) And Convert(int,BOSet.Status) in (0,20))  "
            Case 10                      '10 - Pending to Approve
                strSql &= " And( Convert(int,BOHdr.Status) in (0,20) And Convert(int,BOSet.Status) in (0,20))  "
            Case 70                      '10 - Pending to Approve
                strSql &= " And( Convert(int,BOHdr.Status) in (70) And Convert(int,BOSet.Status) in (0,20))  "
            Case 20                     ' 20 - Hold
                strSql &= " And ( (BOHdr.Status = '20' And ISNULL(BOSet.Status,0) in (0,20) ) Or (Convert(int,BOHdr.Status) in (0,20,70) And ISNULL(BOSet.Status,0) = 20) ) "
            Case 50                     ' 50 - Cancelled
                strSql &= " And ((BOHdr.Status = '50' And ISNULL(BOSet.Status,0) <> 65) Or ISNULL(BOSet.Status,0) = 50) "

            Case 65                     ' 65 - Closed
                strSql &= " And ( (BOHdr.Status = '65' And ISNULL(BOSet.Status,0) <> 50) Or ISNULL(BOSet.Status,0) = 65) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - PO Status -------------------------------------

        ' -- PO Type ---------------------------------------------
        If Val(arrParamString(27)) > 0 Then strSql &= " and BOHdr.OrderType = " & (Val(arrParamString(27)) - 1) & " "
        ' -- End - PO Type ---------------------------------------

        ' -- PO Level --------------------------------------------
        If Trim(arrParamString(28)) <> "" Then
            strSql &= " And BOHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
        End If
        ' -- End - PO Level --------------------------------------

        ' -- Items in Invoice ------------------------------------
        If Val(arrParamString(31)) > 0 Then
            strSql &= " And Inv.pRowID " & IIf(Val(arrParamString(31)) = 2, "not in", "in") & " " & _
                " (Select cInvDtl.InvHdrID from InvoicePoDtl cInvDtl " & _
                " Where cInvDtl.InvHdrID = Inv.pRowID ) "
        End If
        ' -- End - Items -----------------------------------------

        ' -- PO LOG Status ---------------------------------------
        If Trim(arrParamString(32)) <> "" Then strSql &= " and Inv.POLogID = '" & Trim(arrParamString(32)) & "' "
        ' -- End - PO Log Status ---------------------------------

        ' -- Enclosures ------------------------------------------
        If Val(arrParamString(33)) > 0 Then
            strSql &= " And (Select Count(pRowID) from Enclosures e1 " & _
                " Where e1.ContextType = '66' And e1.ContextID = Inv.pRowID) " & IIf(Val(arrParamString(33)) = 2, " < 1 ", " > 0 ") & " "
        End If
        ' -- End - Enclosures ------------------------------------

        ' -- Comments  -------------------------------------------
        Select Case Val(arrParamString(34))
            Case 1        ' Have comments unread
                strSql &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '66' And c1.ContextID = Inv.pRowID " & _
                    "                       /* Comment Not Read by User */ " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '66' And c1.ContextID = Inv.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select
        ' -- End - Comments --------------------------------------

        ' -- Search ----------------------------------------------
        strValue = Trim(arrParamString(46))
        If Trim(strValue) <> "" Then
            Select Case Val(arrParamString(30))
                Case 0                         ' Item
                    strSql &= " And (Inv.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or ISNULL(awb.AWBNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or ISNULL(awb.HAWBNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or ISNULL(Vsl.VesselDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or Cust.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or Ven.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or lrST.UserName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or Inv.PreCarrigeBy Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or Inv.PlaceReceipt Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or GenL.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or GenD.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or gd.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or Inv.FinalDestinaton Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " ) "
                Case 1                         ' Purchase Order
                    strSql &= " And (BOHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or ISNULL(BOHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or BOHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or BOHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or BOHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "       ) "
                Case 2                         ' Item
                    strSql &= " And (SetItem.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or SetItem.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "           Or SetItem.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or BOSet.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or BOSet.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or BOSet.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or BOSet.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or BOSet.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "       ) "
            End Select
        End If
        ' -- End - Search ----------------------------------------

        ' -- One SKU ---------------------------------------------
        If Trim(arrParamString(80)) <> "" Then
            strSql &= " and BOSet.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl Where POItemDtl.POItemHdrID = BOSet.pRowID And POItemDtl.ItemID = '" & Trim(arrParamString(80)) & "') "
        End If
        ' -- End - One SKU ---------------------------------------

        ' -- Selection Criteria ----------------------------------
        strSql &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, Inv.POType) < 50 Then ISNULL(Inv.CustomerID,'') Else ISNULL(Inv.CompanyID,'') End)", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp(" (Case When Convert(int, Inv.POType) < 20 Or Convert(int, Inv.POType) > 50 Then ISNULL(Inv.VendorID,'') Else ISNULL(Inv.CompanyID,'') End) ", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("Inv.PortofLoading", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("Inv.PortofDischarge", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("Inv.PaymentID", Trim(arrParamString(85)))
        strSql &= FrontObject.GetMultiSelectionHelp("Inv.ShipVia", Trim(arrParamString(86)))
        strSql &= FrontObject.GetMultiSelectionHelp("BOHdr.SeasonID", Trim(arrParamString(87)))
        strSql &= FrontObject.GetMultiSelectionHelp("BOHdr.ProjectName", Trim(arrParamString(88)))
        strSql &= FrontObject.GetMultiSelectionHelp("Inv.CompanyId", Trim(arrParamString(89)))

        ' Product Category
        strSql &= FrontObject.GetMultiSelectionHelp("GenProdSubCatg.chrVal1", Trim(arrParamString(90)))
        ' -- End - Selection Criteria ----------------------------
        ' ==============================================================================================

        'Order By
        strSql &= " Order By Inv.pRowID"
        ds = CommonFxn.GetData(strSql)
        dtRep = ds.Tables(0)
        ' =====================================================================================================

        InvoiceListing021 = dtRep
    End Function
#End Region

#Region " 023 - Generate - Vessel Listing "
    Public Function VesselListing023() As DataTable
        Dim strSql, strValue As String
        strReportName = "Shipping Consolidation Listing"

        strValue = ""


        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Enclosures_ ,'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
                "                           Where (e1.ContextType = '67' And e1.ContextID = VH.pRowID) " & _
                "                   )) + ' Enclosure(s)' as Enclosures_ ,"
        Else
            strValue &= "0 As Enclosures_, "
        End If

        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                "                   Where ( (c1.ContextType = '67' And c1.ContextID = VH.pRowID) ) " & _
                "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
                "       )) " & _
                " + ' of ' + " & _
                " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                "                   Where ( (c1.ContextType = '67' And c1.ContextID = VH.pRowID) ) " & _
                "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If
        '===============================================================================================
        strSql = " Select ISNULL(VH.pRowID,'') as _H_pRowID, ISNULL(VH.VesselDescr,'') as Vessel,'' As InvoiceNo, " & _
               " ISNULL(GMShip.MainDescr,0) as Ship_Via, " & _
               " ISNULL(GMLoad.MainDescr,'') as Port_of_Loading, " & _
               " ISNULL(GMDisc.MainDescr,'') as Port_of_Discharge, " & _
               " ISNULL(shLR.UserName,'') as L_R, " & _
               " VH.ETD as ETD, VH.ETA as ETA, " & _
               " VH.ActETD as Sailed_Out, VH.ActETA as In_store, " & _
               " ISNULL(VH.Remarks,'') as Remarks, " & _
               " VH.recAddDt as Created_on, ISNULL(umAdd.UserName,'') As Created_by, " & _
               " VH.recDt as Modified_on, ISNULL(um.UserName,'') As Modified_by, " & _
               " ISNULL((select Count(*) from VesselAWBDtl " & _
               "        Where VesselHdrID = VH.pRowID),0) as No_Of_AWB, " & _
               " ISNULL((select Count(*) from VesselContainerDtl " & _
               "        Where VesselHdrID = VH.pRowID),0) as No_Of_Containers, " & _
               " ISNULL((Select Sum(NoofCarton) from VesselContainerCartonsDtl vcdtl " & _
               "        Inner join VesselContainerDtl vc on vc.pRowID = vcdtl.vesselContainerRowID " & _
               "        Where vc.VesselHdrID=VH.pRowID),0) as No_Of_Cartons, " & _
               " ISNULL((Select Sum(ip.ShippedQty) From InvoicePODtl ip " & _
               "        Inner Join InvoiceHdr ih on ih.pRowID = ip.InvHdrID " & _
               "        Inner Join VesselAWBDtl va on va.pRowID = ih.AWBNo " & _
               "        Where va.VesselHdrID = VH.pRowID),0) as No_Of_Pieces, " & strValue & _
               " ISNULL((Select Sum(ih.TotalCBM ) From InvoiceHdr ih 	 	    " & _
               "        Inner Join VesselAWBDtl va on va.pRowID = ih.AWBNo    	" & _
               "        Where va.VesselHdrID = VH.pRowID),0) as Total_CBM " & _
               " From VesselHeader VH " & _
               " Left join SubTeamHeader shLR On shLR.pRowID = VH.LRTeamID " & _
               " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID " & _
               " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID " & _
               " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID " & _
               " Left outer join UserMaster um On um.pUserID = VH.recUser " & _
               " Left outer join UserMaster umAdd On umAdd.pUserID = VH.recAddUser " & _
               " Where 1=1 "

        If ContactType > 0 Then
            ' Final Consolidation
            strValue = " Select va0.VesselHdrID from VesselAWBDtl va0 " & _
                "       Where va0.VesselHdrID = VH.pRowID " & _
                "           And " & IIf(ContactType = 2, "va0.VendorID", "va0.CustomerID") & " = '" & ContactID & "' "

            ' Initial Consolidation
            strValue &= "       UNION                " & _
                "   Select vi0.VesselHdrID from VesselPOItemDtl vi0 " & _
                "       Inner Join POItemHdr POItem on POItem.pRowID = vi0.POItemHdrRowID " & _
                "       Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                "       Where vi0.VesselHdrID = VH.pRowID " & _
                "           And " & IIf(ContactType = 2, "POHdr.VendorID", "POHdr.CustomerID") & _
                "                       = '" & ContactID & "' "
            strSql &= " And VH.pRowID in (" & strValue & ") "
        End If

        '-- Advance Search ----------------------------------------------------------------------
        ' -- Period --------------------------------------
        Select Case Val(arrParamString(24))

            Case 21, 22, 23, 24, 98, 99     ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In Store; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 21, "ETD", IIf(Val(arrParamString(24)) = 22, "ETA", IIf(Val(arrParamString(24)) = 23, "ActETD", "ActETA")))))
                strSql &= " And VH." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, VH." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 25      ' 25 - AWB Date
                strValue = "AWBDate"
                strSql &= " And VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                            " Where AWB." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, AWB." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " ) "

            Case 26, 27, 28      ' 26 - Invoice Date; 27 - Shipping Date; 28 - EP Copy Receipt Date
                strValue = IIf(Val(arrParamString(24)) = 26, "InvDt", IIf(Val(arrParamString(24)) = 27, "SBDate", "EPCopyReceiptDate"))
                strSql &= " And VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                            " Inner Join InvoiceHdr IHdr On IHdr.AWBNo = AWB.pRowID	" & _
                            " Where IHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, IHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " ) "
                '-----------------------------------------------------------------------------------

            Case 2      ' 2 - Buyer PO Date
                strValue = "BuyerPODt"
                strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                          " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                          " Inner Join POHdr POHdr on POHdr.pRowID  = POItemH.POID " & _
                          " Where POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                          " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " )"
                'strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                '   " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 11, 12, 13, 14, 15, 17, 18
                If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    strValue = "ISNULL(POItem.ETD,ISNULL(POItem.ExtendedDt,ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt)))"
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    strValue = "ISNULL(POItem.ExtendedDt,ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt))"
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "POItem.ExtendedDt"
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "POItem.ExFactory"
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "POItem.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "POItem.DeliveryDt"
                End If
                strSql &= " And VH.pRowID in (Select vItem.VesselHdrID From VesselPOItemDtl vItem" & _
                          " Inner Join POItemHdr POItem on POItem.pRowID = vItem.POItemHdrRowID " & _
                          " Where " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                          " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " )"
                'strSql &= " And POItem." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                '         " And DateAdd(d, -1, POItem." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                '-------------------------------------------------------------------------------

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period --------------------------------

        ' -- Status --------------------------------------
        Select Case Val(arrParamString(26))
            Case 11        ' 11 - Initial
                strSql &= " And VH.pRowID not in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                            " Where AWB.VesselHdrID = VH.pRowID) " & _
                            " And VH.ActETD is null "

            Case 12        ' 12 - Final
                strSql &= " And VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                            " Where AWB.VesselHdrID = VH.pRowID) " & _
                            " And VH.ActETD is null "

            Case 13        ' 13 - Sailed Out
                strSql &= " And VH.ActETD is not null "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Status ------------------------------

        Select Case Val(arrParamString(28))
            Case 1        ' Have comments unread
                strSql &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '67' And c1.ContextID = VH.pRowID " & _
                    "                       /* Comment Not Read by User */ " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '67' And c1.ContextID = VH.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select
        '--------------------------------------------------------------------------------------

        ' -- Search ------------------------------------
        If Trim(arrParamString(43)) <> "" Then
            strValue = Trim(arrParamString(43))
            Select Case Val(arrParamString(27))

                Case 31     'Vessel
                    strSql &= " And (VH.VesselDescr Like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(VH.Remarks,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(GMShip.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(GMLoad.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(GMDisc.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(shLR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " ) "

                Case 11             ' 11 - PO
                    strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                                " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                                " Inner Join POHdr POHdr on POHdr.pRowID  = POItemH.POID " & _
                                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                                " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                                " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                                " Where vIt.VesselHdrID = VH.pRowID " & _
                                " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                                " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) " & _
                                " ) "

                Case 21     'Item
                    strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                                " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                                " Where vIt.VesselHdrID = VH.pRowID " & _
                                " And (POItemH.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                                "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                                "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                                "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                                "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                                "           Where POItemDtl.POItemHdrID = POItemH.pRowID " & _
                                "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                                "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   ) " & _
                                "           ) " & _
                                "   ) " & _
                                " ) "


                Case 22     'Voyage
                    strSql &= " And ( ISNULL(GMShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           "   ) "

                Case 32     'AWB/BL No
                    strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                                "   From VesselAWBDtl AWB2 " & _
                                "   Where AWB2.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(AWB2.AWBNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 33     'HAWB No
                    strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                                "   From VesselAWBDtl AWB2 " & _
                                "   Where AWB2.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(AWB2.HAWBNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 34     'Invoice
                    strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID From VesselAWBDtl AWB2 " & _
                               "   Inner Join InvoiceHdr InvHdr On InvHdr.AWBNo = AWB2.pRowID	" & _
                               "   Left Join AssoHeader Cust On Cust.pRowID = InvHdr.CustomerID " & _
                               "   Left Join AssoHeader Ven On Ven.pRowID = InvHdr.VendorID " & _
                               "   Left Join SubTeamHeader lrST on lrST.pRowID = InvHdr.LRID " & _
                               "   Left Join GenMst GenL On GenL.pGenRowID = InvHdr.PortofLoading " & _
                               "   Left Join GenMst GenD On GenD.pGenRowID = InvHdr.PortofDischarge " & _
                               "   Left join GenMst gd On gd.pGenRowID = InvHdr.ShipVia " & _
                               "   Where AWB2.VesselHdrID = VH.pRowID " & _
                               "   And ( InvHdr.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or Cust.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or Ven.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or lrST.UserName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or InvHdr.PreCarrigeBy Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or InvHdr.PlaceReceipt Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or GenL.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or GenD.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or gd.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or InvHdr.FinalDestinaton Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "    ) " & _
                               " ) "

                Case 35     'Shipping No
                    strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID From VesselAWBDtl AWB2 " & _
                                "   Inner Join InvoiceHdr InvHdr On InvHdr.AWBNo = AWB2.pRowID	" & _
                                "   Where AWB2.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(InvHdr.SBNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 36     'Container No
                    strSql &= " And VH.pRowID in (Select Con1.VesselHdrID " & _
                                "   From VesselContainerDtl Con1 " & _
                                "   Where Con1.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(Con1.ContainerNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 12     'Customer
                    strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                                "   From VesselAWBDtl AWB2 " & _
                                "   Inner Join AssoHeader AssH " & _
                                "       On AssH.pRowID = AWB2.CustomerID " & _
                                "   Where AWB2.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 13     'Vendor
                    strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                                "   From VesselAWBDtl AWB2 " & _
                                "   Inner Join AssoHeader AssH " & _
                                "       On AssH.pRowID = AWB2.vendorID " & _
                                "   Where AWB2.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case Else   ' ALL
                    strSql &= " And (VH.VesselDescr Like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(VH.Remarks,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(GMShip.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(GMLoad.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(GMDisc.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(shLR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' "
                    ' -- Check Initial Conolidations ------------
                    strSql &= " Or VH.pRowID in (Select vItem.VesselHdrID From VesselPOItemDtl vItem" & _
                                "           Inner Join POItemHdr POItem on POItem.pRowID = vItem.POItemHdrRowID " & _
                                "           Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                                "           Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                                "           Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                                "           Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                                "           Left Join SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                                "           Left Join SubTeamHeader shQR on shMR.pRowID = POHdr.QRID " & _
                                "           Left Join ItemMst SetItem On SetItem.pRowID = POItem.ItemID " & _
                                "           Where vItem.VesselHdrID = VH.pRowID " & _
                                "               And ( ISNULL(POHdr.BuyerPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.IIPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.FileNumber,'')like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(strValue, 3), "'", "''") & "%' " & _
                                "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(strValue, 2), "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.CustomerItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.CustomerItemRef2,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.ItemSet,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.VendorItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Team.TeamDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(shMR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(shQR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                ) " & _
                                "    ) "
                    ' --------------------------------------------
                    ' -- Check AWB Details -----------------------
                    strSql &= " Or VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                                "           Inner join AssoHeader Cust On Cust.pRowID = AWB.CustomerID " & _
                                "           Inner join AssoHeader Ven On Ven.pRowID = AWB.VendorID " & _
                                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                                "           Inner Join POItemHdr BOSet On BOSet.pRowID = iItem.PoItemHdrID " & _
                                "           Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
                                "           Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
                                "           Where AWB.VesselHdrID = VH.pRowID " & _
                                "               And ( ISNULL(AWB.AWBNo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(AWB.HAWBNo,'')  like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(iHdr.InvNo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOHdr.BuyerPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOHdr.IIPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOHdr.pRowID,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(strValue, 3), "'", "''") & "%' " & _
                                "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(strValue, 2), "'", "''") & "%' " & _
                                "                    Or ISNULL(BOSet.CustomerItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOSet.CustomerItemRef2,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOSet.ItemSet,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOSet.VendorItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                ) " & _
                                "    ) "
                    ' --------------------------------------------
                    ' -- Check Container Details -----------------
                    strSql &= " Or VH.pRowID in (Select VCD.VesselHdrID From VesselContainerDtl VCD " & _
                                "           Left Join GenMSt GM On GM.GenID = '325' And GM.pGenRowID = VCD.ContainerTypeID " & _
                                "           Where VCD.VesselHdrID = VH.pRowID " & _
                                "               And ( ISNULL(VCD.ContainerNo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(GM.MainDescr,'')  like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                ) " & _
                                "    ) "
                    ' --------------------------------------------
                    strSql &= " ) "

            End Select
        End If
        ' -- End Search --------------------------------

        ' -- Selection Criteria ------------------------
        ' Customer, Vendor
        If Trim(arrParamString(81)) <> "" Then
            ' Final Consolidation
            strValue = " Select va0.VesselHdrID from VesselAWBDtl va0 " & _
                " Where va0.VesselHdrID = VH.pRowID And va0.vendorid in (" & Trim(arrParamString(81) & ")")
            If CommonFxn.User.ContactType > 0 Then
                strValue &= "       And " & IIf(CommonFxn.User.ContactType = 2, "va0.VendorID", "va0.CustomerID") & _
                    "               = '" & CommonFxn.User.ContactID & "' "
            End If
            'strSql &= FrontObject.GetMultiSelectionHelp("va0.CustomerID", Trim(arrParamString(81)))
            ' strSql &= FrontObject.GetMultiSelectionHelp("va0.VendorID", Trim(arrParamString(82)))

            ' Initial Consolidation
            strValue &= "       UNION                " & _
                "   Select vi0.VesselHdrID from VesselPOItemDtl vi0 " & _
                "       Inner Join POItemHdr POItem on POItem.pRowID = vi0.POItemHdrRowID " & _
                "       Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                "       Where vi0.VesselHdrID = VH.pRowID "
            If CommonFxn.User.ContactType > 0 Then
                strValue &= "       And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.VendorID", "POHdr.CustomerID") & _
                    "               = '" & CommonFxn.User.ContactID & "' "
            End If
            ' strSql &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, POHdr.POType) < 50 Then ISNULL(POHdr.CustomerID,'') Else ISNULL(POHdr.CompanyID,'') End)", Trim(arrParamString(81)))
            ' strSql &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, POHdr.POType) < 20 Or Convert(int, POHdr.POType) > 50 Then ISNULL(POHdr.VendorID,'') Else ISNULL(POHdr.CompanyID,'') End)", Trim(arrParamString(81)))

            strSql &= " And VH.pRowID in (" & strValue & ") "
        End If

        'L R
        strSql &= FrontObject.GetMultiSelectionHelp("VH.LRTeamID", Trim(arrParamString(86)))

        'Ship Via
        strSql &= FrontObject.GetMultiSelectionHelp("VH.ShipViaID", Trim(arrParamString(85)))

        'Port of Loading
        strSql &= FrontObject.GetMultiSelectionHelp("VH.PortLoadingID", Trim(arrParamString(82)))

        'Port of Discharge
        strSql &= FrontObject.GetMultiSelectionHelp("VH.PortDischargeID", Trim(arrParamString(83)))

        'Container Type
        strSql &= FrontObject.GetMultiSelectionHelp("Con.ContainerTypeID", Trim(arrParamString(87)), "VH.pRowID in (Select Con.VesselHdrID " & _
                " From VesselContainerDtl Con Where 1=1 ##WHERE##)")

        ' -- End - Selection Criteria ------------------

        '-- End Advance Search ------------------------------------------------------------------
        strSql &= " Order by ETD desc "

        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        VesselListing023 = ds.Tables(0)
    End Function
#End Region

#Region " 280 & 282 - Generate - PO Vessel Listing "
    Public Function POVesselListing0280() As DataTable
        Dim strSql, strValue As String
        strReportName = "Shipping Consolidation Listing - Detail"

        strSql = " Select ISNULL(VH.pRowID,'') as _H_VslpRowID,Inv.pRowID as _H_InvpRowID, " & _
            " InvItem.pRowID as _H_InvDtlID, " & _
            " ISNULL(VH.VesselDescr,'') as Vessel, ISNULL(GMShip.MainDescr,0) as Ship_Via,  " & _
            " ISNULL(GMLoad.MainDescr,'') as Port_of_Loading,ISNULL(GMDisc.MainDescr,'') as Port_of_Discharge,  " & _
            " ISNULL(shLR.UserName,'') as L_R, ISNULL(VH.Remarks,'') as Remarks,VH.recAddDt as Vessel_Created_on, " & _
            " ISNULL(umAdd.UserName,'') As Vessel_Created_by,VH.recDt as Vessel_Modified_on, ISNULL(um.UserName,'') As Vessel_Modified_by, " & _
            " Status = (Case When VH.ActETD is not null Then 'Sailed-out'       " & _
            "	 When VH.ActETD is null And Inv.AWBNo is not null Then 'Loaded' " & _
            "	 Else (Case Inv.Status When '50' Then 'Cancel' When '20' Then 'Ready' Else 'In-progress' End)            End), " & _
            " ISNULL(AssoAddShip.DisplayName,'') as Ship_To,  ISNULL(AssoAddBill.DisplayName,'') as Bill_To,ISNULL(Inv.FinalDestinaton,'') As Final_Destinaton," & _
            " IsNulL(Inv.PreCarrigeBy,'') As Pre_Carrige_by, IsNulL(Inv.PlaceReceipt,'') As Place_of_Receipt,  " & _
            " AWB_No = ISNULL(awb.AWBNo,'') + (Case When ISNULL(awb.HAWBNo,'') = '' Then '' Else ISNULL(awb.HAWBNo,'') End),  " & _
            " /*Qunatity and Price*/ " & _
            " ISNULL(BOSet.Qty,0) As Order_Quantity, " & _
            " Purchase_Order_Item_Value = (Case When BOHdr.Status = '50' Or ISNULL(BOSet.Status,0) = 50 Then 0 " & _
            "                       Else (ISNULL(BOSet.Price,0)*ISNULL(BOSet.Qty,0)) End), " & _
            " Purchase_Order_Item_CBM = (Case When ISNULL(BOSet.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOSet.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Item_Weight = (Case When ISNULL(BOSet.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOSet.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(BOSet.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " POStat.NoOfSKU As Number_of_Items, POStat.Amount As Purchase_Order_Value, " & _
            " Purchase_Order_CBM = (Case When ISNULL(BOHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOHdr.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Weight = (Case When ISNULL(BOHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOHdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(BOHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " InvItem.ShippedQty as Shipped_Quantity, InvItem.NetValue as Net_Value, " & _
            " InvItem.NetInvoiceValue as Net_Invoice_Value, InvItem.NetFOBValue as Net_FOB_Value, " & _
            " ISNULL(InvItem.Price,0) As Price_Per_Unit,  InvItem.DiscountPer as Discount_Percentage,   " & _
            " InvItem.DiscountAmt as Discount_Amount, InvItem.NetPrice as Net_Price,ISNULL(gdDept.MainDescr,'') As Customer_Department,  " & _
            " Inv.vGoodsValue As Goods_Value, Inv.vInsurance As Insurance_Amount,  " & _
            " Inv.vDuty As Duty, Inv.vForwarding As Forwarding_Charges,  " & _
            " Inv.vCommission As Commission_Amount,  Inv.vDiscount As Discount, Inv.vOtherDdn As Other_Deductions, " & _
            " Inv.vInvoiceValue As Invoice_Value, Inv.vFreight As Freight_Amount, " & _
            " " & _
            " Balance_Quantity = (Case " & _
            "           When Convert(int,BOHdr.Status) in (0,20,70) And ISNULL(BOSet.Status,0) in (0,20) And ISNULL(BOSet.Qty,0) >= ISNULL(BOSet.ShippedQty,0) " & _
            "                           Then ( ISNULL(BOSet.Qty,0) - ISNULL(BOSet.ShippedQty,0) ) " & _
            "           Else 0 End), " & _
            " " & _
            " Balance_Value = (Case " & _
            "           When Convert(int,BOHdr.Status) in (0,20,70) And ISNULL(BOSet.Status,0) in (0,20)  And ISNULL(BOSet.Qty,0) >= ISNULL(BOSet.ShippedQty,0) " & _
            "                           Then ( ISNULL(BOSet.Qty,0) - ISNULL(BOSet.ShippedQty,0) ) * ISNULL(BOSet.Price,0) " & _
            "           Else 0 End), " & _
            " " & _
            " /*Dates*/ " & _
            " VH.ETD as Vessel_ETD, VH.ETA as Vessel_ETA,VH.ActETD as Sailed_Out,VH.ActETA as In_store, " & _
            " BOhdr.BuyerPODt as BuyerPO_Date,BOSet.DeliveryDt as Delivery_Date, BOSet.ConfirmDelDt AS Confirm_Delivery_Date, " & _
            " ISNULL(BOSet.ShipTargetDt,BOSet.ConfirmDelDt) As Ship_Target_Date, " & _
            " BOSet.ExFactory as PO_Ex_Factory_Date,  BOSet.ExtendedDt As Extended_Date, " & _
            " ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt) as Latest_Delivery_Date, " & _
            " ISNULL(BOSet.ETD,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt)) As ETD_as_per_PO, " & _
            " BOSet.InDCDate as In_DC_Date, BOSet.InStoreDate as In_Store_Date, " & _
            " inv.ExFactoryDt as Inv_Ex_Factory_Date , awb.AWBDate As AWB_Date,Inv.InvDt as Invoice_Date,   " & _
            " Inv.GoodRecDt as Goods_Receiving_Date,Inv.SBDate as Shipping_Date, Inv.EPCopyReceiptDate as EPCopyReceipt_Date,  " & _
            " Inv.DcoumentRecDt as Document_Receiving_Date, Inv.ETD As Invoice_Etd,  " & _
            " Inv.FCRNo As FCR_No, Inv.FCRDate As FCR_Date, Inv.PaymentDueDt As Payment_Due_Date, Inv.DocSentDt As Document_Send_Date, " & _
            " Inv.DocRcptDt As Document_Receipt_date, Inv.vPaid As Amount_Paid,Inv.PayDt AS Date_of_Payment,  " & _
            " /*Inovie ,PO*/ " & _
            " Inv.InvNo as Invoice_No,ISNULL(BOHdr.BuyerPONo,'') + (CASE ISNULL(BOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(BOHdr.RevisionNumber,'') END) AS Buyer_PO_No, " & _
            " ISNULL(BOHdr.FileNumber,'') AS FileNumber, ISNULL(BOHdr.IIPONo,'') AS Temporary_PO_No, BOHdr.pRowID As PO_ID, " & _
            " ISNULL(shMR.UserName,'') as M_R_, InvItem.MRApproval as MR_Approval, " & _
            " /* Item*/ " & _
            " ISNULL(SetItem.ItemNo,'') As Item_No, ISNULL(SetItem.ItemDescr,'') As Item_Description, " & _
            " ISNULL(BOSet.ItemSet,'') As Item_Set_Description, " & _
            " ISNULL(BOSet.CustomerItemRef,'') As Customer_Item_Reference,  " & _
            " ISNULL(BOSet.CustomerItemRef2,'') As Customer_Article_No,  " & _
            " ISNULL(BOSet.VendorItemRef,'') As Vendor_Item_Reference,  " & _
            " ISNULL(BOSet.CustomerItemDescr,'') As Customer_Item_Description , " & _
            " Container_No =ISNULL((Select Top 1 vContainer.ContainerNo From InvoicePack iPack        Inner Join VesselContainerCartonsDtl vcCart on vcCart.InvoicePackRowID = iPack.pRowID        Inner Join VesselContainerDtl vContainer on vContainer.pRowID =  vcCart.VesselContainerRowID        Where iPack.InvHdrID = Inv.pRowID),''), " & _
            " /*ISNULL((select Count(*) from VesselAWBDtl        Where VesselHdrID = VH.pRowID),0) as No_Of_AWB,  " & _
            " ISNULL((Select Count(*) from VesselContainerDtl        Where VesselHdrID = VH.pRowID),0) as No_Of_Containers,  " & _
            " ISNULL((Select Sum(NoofCarton) from VesselContainerCartonsDtl vcdtl        Inner join VesselContainerDtl vc on vc.pRowID = vcdtl.vesselContainerRowID        Where vc.VesselHdrID=VH.pRowID),0) as No_Of_Cartons,  " & _
            " ISNULL((Select Sum(ip.ShippedQty) From InvoicePODtl ip        Inner Join InvoiceHdr ih on ih.pRowID = ip.InvHdrID  	    Inner Join VesselAWBDtl va on va.pRowID = ih.AWBNo    	Where va.VesselHdrID = VH.pRowID),0) as No_Of_Pieces  */ " & _
            " ISNULL(gdPOLogStatus.MainDescr,'[Not Selected]') As PO_Log_Status, " & _
            " ISNULL(Inv.POLogStatusChangeID,'') as _H_POLogStatusChangedID, " & _
            " Reason_for_Status_Change = Case when Inv.POLogStatusChangeID is not null then ISNULL(gdStatusReasonChange.Maindescr,'') " & _
            "                   Else Inv.POLogStatusChangeDescr End , " & _
            " Delayed_days = (Case When DateDiff(day,Inv.Etd,VH.ActEtd)< 0 Then 0 Else DateDiff(day,Inv.Etd,VH.ActEtd) End), " & _
            " ISNULL(Cust.DisplayName,'') As Customer, ISNULL(Ven.DisplayName,'') As Vendor, " & _
            " cast(Isnull((Select  Data from dbo.split(BOSet.OpDescr,'x') where ID=2), 0)as money) as Length, " & _
            " cast(Isnull((Select  Data from dbo.split(BOSet.OpDescr,'x')where ID=3), 0)as money) as Height," & _
            " cast(Isnull((Select  Data from dbo.split(BOSet.OpDescr,'x')where ID=4), 0)as money) as Width," & _
            " (ISNULL(BOSet.OPCbm,0)*ISNULL(BOSet.Qty,0)) as Valume, (Isnull(BOSet.OPWt,0)*Isnull(BOSet.Qty,0)) as Weight, " & _
            " ISNULL(GenSea.MainDescr,'') as Season_ " & _
            " From VesselHeader VH   " & _
            " Inner Join VesselAWBDtl awb On awb.VesselHdrID = VH.pRowID " & _
            " Inner Join InvoiceHdr Inv  on Inv.AWBNo = awb.pRowID " & _
            " Inner Join InvoicePODtl InvItem  On InvItem.InvHdrID = Inv.pRowID  " & _
            " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.PoItemHdrID   " & _
            " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID   " & _
            " Left Join POStat On POStat.POID = BOHdr.pRowID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = Inv.CustomerID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = Inv.VendorID " & _
            " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = Inv.ShipTo " & _
            " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = Inv.BillTo " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = BOHdr.BuyerID   " & _
            " Left Join AssoContact Mer On Mer.pRowID = BOHdr.MerchID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = BOHdr.DeptID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID  " & _
            " Left join SubTeamHeader shLR On shLR.pRowID = VH.LRTeamID " & _
            " Left Join SubTeamHeader shMR On shMR.pRowID = BOHdr.MRTeam " & _
            " Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
            " Left Join GenMst GenSea On GenSea.pGenRowID = BOHdr.SeasonID " & _
            " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID  " & _
            " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID  " & _
            " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID  " & _
            " Left outer join UserMaster um On um.pUserID = VH.recUser " & _
            " Left outer join UserMaster umAdd On umAdd.pUserID = VH.recAddUser " & _
            " Left Join GenMst gdPOLogStatus On gdPOLogStatus.GenID='360' And gdPOLogStatus.pGEnRowID =Inv.POLogID " & _
            " Left Join GenMst gdStatusReasonChange On gdStatusReasonChange.GenID='365' And gdStatusReasonChange.pGenRowID = Inv.POLogStatusChangeID " & _
            " Where 1=1 "

        strSql &= " And " & POFxn.GetUserInPOTeamCount(, "BOHdr", ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "

        '-- Advance Search ----------------------------------------------------------------------
        ' -- Period --------------------------------------
        Select Case Val(arrParamString(24))
            Case 21, 22, 23, 24, 98, 99     ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In Store; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 21, "ETD", IIf(Val(arrParamString(24)) = 22, "ETA", IIf(Val(arrParamString(24)) = 23, "ActETD", "ActETA")))))
                strSql &= " And VH." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, VH." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 25      ' 25 - AWB Date
                strValue = "AWBDate"
                strSql &= " And Awb." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, Awb." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 26, 27, 28      ' 26 - Invoice Date; 27 - Shipping Date; 28 - EP Copy Receipt Date
                strValue = IIf(Val(arrParamString(24)) = 26, "InvDt", IIf(Val(arrParamString(24)) = 27, "SBDate", "EPCopyReceiptDate"))
                strSql &= " And Inv." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                   " And DateAdd(d, -1, Inv." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                '-----------------------------------------------------------------------------------

            Case 2      ' 2 - Buyer PO Date
                strValue = "BuyerPODt"
                strSql &= " And BOHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, BOHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 11, 12, 13, 14, 15, 17, 18
                If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(BOSet.ShipTargetDt,BOSet.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    strValue = "ISNULL(BOSet.ETD,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt))"
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    strValue = "ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "BOSet.ExtendedDt"
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "BOSet.ExFactory"
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "BOSet.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "BOSet.DeliveryDt"
                End If
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                '-------------------------------------------------------------------------------

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period --------------------------------

        ' -- Status --------------------------------------
        Select Case Val(arrParamString(26))
            Case 12        ' 12 - Final
                strSql &= " And VH.ActETD is null "
            Case 13        ' 13 - Sailed Out
                strSql &= " And VH.ActETD is not null "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Status ------------------------------

        Select Case Val(arrParamString(28))
            Case 1        ' Have comments unread
                strSql &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '67' And c1.ContextID = VH.pRowID " & _
                    "                       /* Comment Not Read by User */ " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '67' And c1.ContextID = VH.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select
        '--------------------------------------------------------------------------------------

        ' -- Search ------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            Select Case Val(arrParamString(30))
                Case 31     'Vessel
                    strSql &= " And (VH.VesselDescr Like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(VH.Remarks,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(GMShip.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(GMLoad.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(GMDisc.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(shLR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " ) "

                Case 11             ' 11 - PO
                    strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                                " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                                " Inner Join POHdr POHdr on POHdr.pRowID  = POItemH.POID " & _
                                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                                " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                                " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                                " Where vIt.VesselHdrID = VH.pRowID " & _
                                " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                                " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) " & _
                                " ) "

                Case 21     'Item
                    strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                                " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                                " Where vIt.VesselHdrID = VH.pRowID " & _
                                " And (POItemH.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                                "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                                "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                                "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                                "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                                "           Where POItemDtl.POItemHdrID = POItemH.pRowID " & _
                                "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                                "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   ) " & _
                                "           ) " & _
                                "   ) " & _
                                " ) "


                Case 22     'Voyage
                    strSql &= " And ( ISNULL(GMShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           "   ) "

                Case 32     'AWB/BL No
                    strSql &= " And ( ISNULL(awb.AWBNo,'')  like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 33     'HAWB No
                    strSql &= " And ( ISNULL(awb.HAWBNo,'')  like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 34     'Invoice
                    strSql &= " And ( ISNULL(Inv.InvNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or ISNULL(Inv.PreCarrigeBy,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "   Or ISNULL(Inv.PlaceReceipt,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               "    ) "

                Case 35     'Shipping No
                    strSql &= "  And ( ISNULL(Inv.SBNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 36     'Container No
                    strSql &= " And VH.pRowID in (Select Con1.VesselHdrID " & _
                                "   From VesselContainerDtl Con1 " & _
                                "   Where Con1.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(Con1.ContainerNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 12     'Customer
                    strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                                "   From VesselAWBDtl AWB2 " & _
                                "   Inner Join AssoHeader AssH " & _
                                "       On AssH.pRowID = AWB2.CustomerID " & _
                                "   Where AWB2.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 13     'Vendor
                    strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                                "   From VesselAWBDtl AWB2 " & _
                                "   Inner Join AssoHeader AssH " & _
                                "       On AssH.pRowID = AWB2.vendorID " & _
                                "   Where AWB2.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case Else   ' ALL
                    strSql &= " And (VH.VesselDescr Like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(VH.Remarks,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(GMShip.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(GMLoad.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(GMDisc.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(shLR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' "
                    ' -- Check Initial Conolidations ------------
                    strSql &= " Or VH.pRowID in (Select vItem.VesselHdrID From VesselPOItemDtl vItem" & _
                                "           Inner Join POItemHdr POItem on POItem.pRowID = vItem.POItemHdrRowID " & _
                                "           Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                                "           Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                                "           Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                                "           Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                                "           Left Join SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                                "           Left Join SubTeamHeader shQR on shMR.pRowID = POHdr.QRID " & _
                                "           Left Join ItemMst SetItem On SetItem.pRowID = POItem.ItemID " & _
                                "           Where vItem.VesselHdrID = VH.pRowID " & _
                                "               And ( ISNULL(POHdr.BuyerPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.FileNumber,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.IIPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(strValue, 3), "'", "''") & "%' " & _
                                "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(strValue, 2), "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.CustomerItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.CustomerItemRef2,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.ItemSet,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.VendorItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Team.TeamDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(shMR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(shQR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                ) " & _
                                "    ) "
                    ' --------------------------------------------
                    ' -- Check AWB Details -----------------------
                    strSql &= " Or VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                                "           Inner join AssoHeader Cust On Cust.pRowID = AWB.CustomerID " & _
                                "           Inner join AssoHeader Ven On Ven.pRowID = AWB.VendorID " & _
                                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                                "           Inner Join POItemHdr BOSet On BOSet.pRowID = iItem.PoItemHdrID " & _
                                "           Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
                                "           Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
                                "           Where AWB.VesselHdrID = VH.pRowID " & _
                                "               And ( ISNULL(AWB.AWBNo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(AWB.HAWBNo,'')  like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(iHdr.InvNo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOHdr.BuyerPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOHdr.FileNumber,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOHdr.IIPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOHdr.pRowID,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(strValue, 3), "'", "''") & "%' " & _
                                "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(strValue, 2), "'", "''") & "%' " & _
                                "                    Or ISNULL(BOSet.CustomerItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOSet.CustomerItemRef2,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOSet.ItemSet,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(BOSet.VendorItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                ) " & _
                                "    ) "
                    ' --------------------------------------------
                    ' -- Check Container Details -----------------
                    strSql &= " Or VH.pRowID in (Select VCD.VesselHdrID From VesselContainerDtl VCD " & _
                                "           Left Join GenMSt GM On GM.GenID = '325' And GM.pGenRowID = VCD.ContainerTypeID " & _
                                "           Where VCD.VesselHdrID = VH.pRowID " & _
                                "               And ( ISNULL(VCD.ContainerNo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(GM.MainDescr,'')  like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                ) " & _
                                "    ) "
                    ' --------------------------------------------
                    strSql &= " ) "

            End Select
        End If
        ' -- End Search --------------------------------

        ' -- Selection Criteria ------------------------
        ' Customer
        strSql &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, Inv.POType) < 50 Then ISNULL(Inv.CustomerID,'') Else ISNULL(Inv.CompanyID,'') End)", Trim(arrParamString(81)))

        ' Vendor
        strSql &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, Inv.POType) < 20 Or Convert(int, Inv.POType) > 50 Then ISNULL(Inv.VendorID,'') Else ISNULL(Inv.CompanyID,'') End)", Trim(arrParamString(82)))

        ' Season
        strSql &= FrontObject.GetMultiSelectionHelp("BOHdr.SeasonID", Trim(arrParamString(83)))

        'L R
        strSql &= FrontObject.GetMultiSelectionHelp("VH.LRTeamID", Trim(arrParamString(84)))

        'Ship Via
        strSql &= FrontObject.GetMultiSelectionHelp("VH.ShipViaID", Trim(arrParamString(85)))

        'Port of Loading
        strSql &= FrontObject.GetMultiSelectionHelp("VH.PortLoadingID", Trim(arrParamString(86)))

        'Port of Discharge
        strSql &= FrontObject.GetMultiSelectionHelp("VH.PortDischargeID", Trim(arrParamString(87)))

        'Container Type
        strSql &= FrontObject.GetMultiSelectionHelp("Con.ContainerTypeID", Trim(arrParamString(88)), "VH.pRowID in (Select Con.VesselHdrID " & _
                " From VesselContainerDtl Con Where 1=1 ##WHERE## ) ")
        ' -- End - Selection Criteria ------------------

        '-- End Advance Search ------------------------------------------------------------------
        strSql &= " Order by VH.ETD,ISNULL(BOHdr.BuyerPONo,'') desc "

        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        POVesselListing0280 = ds.Tables(0)
    End Function
    Public Function POVesselListing0282() As DataTable
        Dim strSql, strValue As String
        strReportName = "Initial Consolidation Listing - Detail"

        strSql = "Select ISNULL(VH.pRowID,'') as _H_VslpRowID, " & _
            "ISNULL(VH.VesselDescr,'') as Vessel, ISNULL(GMShip.MainDescr,0) as Ship_Via,   " & _
            "ISNULL(GMLoad.MainDescr,'') as Port_of_Loading,ISNULL(GMDisc.MainDescr,'') as Port_of_Discharge,   " & _
            "ISNULL(shLR.UserName,'') as L_R, ISNULL(VH.Remarks,'') as Remarks,VH.recAddDt as Vessel_Created_on,   " & _
            "ISNULL(umAdd.UserName,'') As Vessel_Created_by,VH.recDt as Vessel_Modified_on,  " & _
            "ISNULL(um.UserName,'') As Vessel_Modified_by,     " & _
            "/*Qunatity and Price*/   " & _
            "ISNULL(BOSet.Qty,0) As Order_Quantity,   " & _
            "ISNULL((Select SUM(n1.ShippedQty) From VesselPOItemDtl n1  " & _
            "Where n1.POItemHdrRowID = BOSet.pRowID  And n1.VesselHdrID <> VPOI.VesselHdrID ),0) as Planned_Till_Date, " & _
            "Purchase_Order_Item_Value = (Case When BOHdr.Status = '50' Or ISNULL(BOSet.Status,0) = 50 " & _
            "       Then 0 Else (ISNULL(BOSet.Price,0)*ISNULL(BOSet.Qty,0)) End),   " & _
            "Purchase_Order_Item_CBM = (Case When ISNULL(BOSet.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOSet.CBM,0),12,3))) Else '' End),   " & _
            "Purchase_Order_Item_Weight = (Case When ISNULL(BOSet.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOSet.Weight,0),12,3)))                +' '+ (Case ISNULL(BOSet.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End),   " & _
            "POStat.NoOfSKU As Number_of_Items, POStat.Amount As Purchase_Order_Value,   " & _
            "VPOI.ShippedQty As Shipped_Qty, VPOI.CBMPerUnit As CBM_Per_Unit, VPOI.WtPerUnit As Weight_Per_Unit, " & _
            "Purchase_Order_CBM = (Case When ISNULL(BOHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOHdr.CBM,0),12,3))) Else '' End),   " & _
            "Purchase_Order_Weight = (Case When ISNULL(BOHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(BOHdr.Weight,0),12,3)))  " & _
            "               +' '+ (Case ISNULL(BOHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " /*Dates*/   " & _
            "VH.ETD as Vessel_ETD, VH.ETA as Vessel_ETA,VH.ActETD as Sailed_Out,VH.ActETA as In_store, " & _
            "BOhdr.BuyerPODt as BuyerPO_Date,BOSet.DeliveryDt as Delivery_Date, BOSet.ConfirmDelDt AS Confirm_Delivery_Date, " & _
            " ISNULL(BOSet.ShipTargetDt,BOSet.ConfirmDelDt) As Ship_Target_Date, " & _
            " BOSet.ExFactory as PO_Ex_Factory_Date,  BOSet.ExtendedDt As Extended_Date, " & _
            " ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt) as Latest_Delivery_Date, " & _
            " ISNULL(BOSet.ETD,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt)) As ETD_as_per_PO, " & _
            " BOSet.InDCDate as In_DC_Date, BOSet.InStoreDate as In_Store_Date, " & _
            "/*Inovie ,PO*/   " & _
            " ISNULL(BOHdr.BuyerPONo,'') + (CASE ISNULL(BOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(BOHdr.RevisionNumber,'') END) AS Buyer_PO_No, " & _
            " ISNULL(BOHdr.FileNumber,'') AS FileNumber, Convert(int, BOHdr.POType) As _h_POTypeID, " & _
            " ISNULL(BOHdr.IIPONo,'') AS Temporary_PO_No, BOHdr.pRowID As PO_ID, ISNULL(shMR.UserName,'') as M_R_,  " & _
            " /* Item*/  ISNULL(SetItem.ItemNo,'') As Item_No, ISNULL(SetItem.ItemDescr,'') As Item_Description,   " & _
            " ISNULL(BOSet.ItemSet,'') As Item_Set_Description, " & _
            " ISNULL(BOSet.CustomerItemRef,'') As Customer_Item_Reference, " & _
            " ISNULL(BOSet.CustomerItemRef2,'') As Customer_Article_No, " & _
            " ISNULL(BOSet.VendorItemRef,'') As Vendor_Item_Reference, " & _
            " ISNULL(BOSet.CustomerItemDescr,'') As Customer_Item_Description ,  " & _
            " ISNULL(Cust.DisplayName,'') As Customer,ISNULL(gdDept.MainDescr,'') As Customer_Department, " & _
            " Vendor = (Case When Convert(int, BOHdr.POType) < 20 Then ISNULL(Ven.DisplayName,'') Else ISNULL(Co.DisplayName,'') End), " & _
            " ISNULL(GenSea.MainDescr,'') as Season_ " & _
            " From VesselHeader VH     " & _
            " Inner Join VesselPoitemdtl VPOI On VPOI.VesselHdrID = VH.pRowID " & _
            " Inner Join POItemHdr BOSet On BOSet.pRowID = VPOI.PoItemHdrRowID " & _
            " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
            " Left Join POStat On POStat.POID = BOHdr.pRowID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = BOHdr.CustomerID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = BOHdr.VendorID " & _
            " Left Join AssoHeader Co On Co.pRowID = BOHdr.CompanyID " & _
            " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = BOHdr.ShipTo " & _
            " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = BOHdr.BillTo " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = BOHdr.BuyerID " & _
            " Left Join AssoContact Mer On Mer.pRowID = BOHdr.MerchID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = BOHdr.DeptID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
            " Left join SubTeamHeader shLR On shLR.pRowID = VH.LRTeamID " & _
            " Left Join SubTeamHeader shMR On shMR.pRowID = BOHdr.MRTeam " & _
            " Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
            " Left Join GenMst GenSea On GenSea.pGenRowID = BOHdr.SeasonID " & _
            " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID " & _
            " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID " & _
            " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID " & _
            " Left outer join UserMaster um On um.pUserID = VH.recUser " & _
            " Left outer join UserMaster umAdd On umAdd.pUserID = VH.recAddUser " & _
            " Where 1=1 "

        strSql &= " And " & POFxn.GetUserInPOTeamCount(, "BOHdr", ContactType, UserID, IsSrMgmt, ContactID, AssoContactID) & " > 0 "

        ' -- PO Types ------------------------------------------------------
        'strSql &= " And Convert(int, BOHdr.POType) < 50 "
        'If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
        '    strSql &= " And Convert(int, BOHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        'End If
        ' ------------------------------------------------------------------

        '-- Advance Search ----------------------------------------------------------------------
        ' -- Period --------------------------------------
        Select Case Val(arrParamString(24))

            Case 21, 22, 23, 24, 98, 99     ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In Store; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 21, "ETD", IIf(Val(arrParamString(24)) = 22, "ETA", IIf(Val(arrParamString(24)) = 23, "ActETD", "ActETA")))))
                strSql &= " And VH." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, VH." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                'Case 25      ' 25 - AWB Date
                '    strValue = "AWBDate"
                '    strSql &= " And Awb." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                '        " And DateAdd(d, -1, Awb." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                'Case 26, 27, 28      ' 26 - Invoice Date; 27 - Shipping Date; 28 - EP Copy Receipt Date
                '    strValue = IIf(Val(arrParamString(24)) = 26, "InvDt", IIf(Val(arrParamString(24)) = 27, "SBDate", "EPCopyReceiptDate"))
                '    strSql &= " And Inv." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                '       " And DateAdd(d, -1, Inv." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                '-----------------------------------------------------------------------------------

            Case 2      ' 2 - Buyer PO Date
                strValue = "BuyerPODt"
                strSql &= " And BOHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, BOHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 11, 12, 13, 14, 15, 17, 18
                If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(BOSet.ShipTargetDt,BOSet.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    strValue = "ISNULL(BOSet.ETD,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt))"
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    strValue = "ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "BOSet.ExtendedDt"
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "BOSet.ExFactory"
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "BOSet.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "BOSet.DeliveryDt"
                End If
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                '-------------------------------------------------------------------------------

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period --------------------------------

        ' -- Status --------------------------------------
        'Select Case Val(arrParamString(26))
        '    Case 12        ' 12 - Final
        '        strSql &= " And VH.ActETD is null "
        '    Case 13        ' 13 - Sailed Out
        '        strSql &= " And VH.ActETD is not null "
        '    Case Else       ' ALL
        '        ' DO Nothing
        'End Select
        ' -- End - Status ------------------------------

        Select Case Val(arrParamString(28))
            Case 1        ' Have comments unread
                strSql &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '67' And c1.ContextID = VH.pRowID " & _
                    "                       /* Comment Not Read by User */ " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '67' And c1.ContextID = VH.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select
        '--------------------------------------------------------------------------------------

        ' -- Search ------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            Select Case Val(arrParamString(30))
                Case 31     'Vessel
                    strSql &= " And (VH.VesselDescr Like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(VH.Remarks,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(GMShip.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(GMLoad.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(GMDisc.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " Or ISNULL(shLR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                " ) "

                Case 11             ' 11 - PO
                    strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                                " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                                " Inner Join POHdr POHdr on POHdr.pRowID  = POItemH.POID " & _
                                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                                " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                                " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                                " Where vIt.VesselHdrID = VH.pRowID " & _
                                " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                                " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) " & _
                                " ) "

                Case 21     'Item
                    strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                                " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                                " Where vIt.VesselHdrID = VH.pRowID " & _
                                " And (POItemH.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or POItemH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                                "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                                "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                                "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                                "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                                "           Where POItemDtl.POItemHdrID = POItemH.pRowID " & _
                                "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                                "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   ) " & _
                                "           ) " & _
                                "   ) " & _
                                " ) "


                Case 22     'Voyage
                    strSql &= " And ( ISNULL(GMShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " Or ISNULL(GMDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           "   ) "

                    'Case 36     'Container No
                    '    strSql &= " And VH.pRowID in (Select Con1.VesselHdrID " & _
                    '                "   From VesselContainerDtl Con1 " & _
                    '                "   Where Con1.VesselHdrID = VH.pRowID " & _
                    '                "   And ISNULL(Con1.ContainerNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 12     'Customer
                    strSql &= " And VH.pRowID in (Select VPOI.VesselHdrID " & _
                                "   From VesselPoitemdtl VPOI " & _
                                "   Inner Join POItemHdr POItemHdr on POItemHdr.pRowID=VPOI.POItemHdrRowID " & _
                                "   Inner Join POHdr POHdr on POHdr.pRowID=POItemHDr.POID " & _
                                "   Inner Join AssoHeader AssH " & _
                                "       On AssH.pRowID = POHdr.CustomerID " & _
                                "   Where VPOI.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case 13     'Vendor
                    strSql &= " And VH.pRowID in (Select VPOI.VesselHdrID " & _
                                "   From VesselPoitemdtl VPOI " & _
                                "   Inner Join POItemHdr POItemHdr on POItemHdr.pRowID=VPOI.POItemHdrRowID " & _
                                "   Inner Join POHdr POHdr on POHdr.pRowID=POItemHDr.POID " & _
                                "   Inner Join AssoHeader AssH " & _
                                "       On AssH.pRowID = POHdr.VendorID " & _
                                "   Where VPOI.VesselHdrID = VH.pRowID " & _
                                "   And ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                Case Else   ' ALL
                    strSql &= " And (VH.VesselDescr Like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(VH.Remarks,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(GMShip.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(GMLoad.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(GMDisc.MainDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                               " Or ISNULL(shLR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' "
                    ' -- Check Initial Conolidations ------------
                    strSql &= " Or VH.pRowID in (Select vItem.VesselHdrID From VesselPOItemDtl vItem" & _
                                "           Inner Join POItemHdr POItem on POItem.pRowID = vItem.POItemHdrRowID " & _
                                "           Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                                "           Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                                "           Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                                "           Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                                "           Left Join SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                                "           Left Join SubTeamHeader shQR on shMR.pRowID = POHdr.QRID " & _
                                "           Left Join ItemMst SetItem On SetItem.pRowID = POItem.ItemID " & _
                                "           Where vItem.VesselHdrID = VH.pRowID " & _
                                "               And ( ISNULL(POHdr.BuyerPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.FileNumber,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.IIPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(strValue, 3), "'", "''") & "%' " & _
                                "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(strValue, 2), "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.CustomerItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.CustomerItemRef2,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.ItemSet,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(POItem.VendorItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(Team.TeamDescr,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(shMR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                    Or ISNULL(shQR.UserName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                                "                ) " & _
                                "    ) "
                    ' --------------------------------------------
                    '' -- Check AWB Details -----------------------
                    'strSql &= " Or VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                    '            "           Inner join AssoHeader Cust On Cust.pRowID = AWB.CustomerID " & _
                    '            "           Inner join AssoHeader Ven On Ven.pRowID = AWB.VendorID " & _
                    '            "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                    '            "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                    '            "           Inner Join POItemHdr BOSet On BOSet.pRowID = iItem.PoItemHdrID " & _
                    '            "           Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
                    '            "           Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
                    '            "           Where AWB.VesselHdrID = VH.pRowID " & _
                    '            "               And ( ISNULL(AWB.AWBNo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(AWB.HAWBNo,'')  like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(iHdr.InvNo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(BOHdr.BuyerPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(BOHdr.IIPONo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(BOHdr.IIPONo,'') like '" & Replace(FrontObject.PadZeros(strValue, 3), "'", "''") & "%' " & _
                    '            "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(strValue, 2), "'", "''") & "%' " & _
                    '            "                    Or ISNULL(BOSet.CustomerItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(BOSet.ItemSet,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(BOSet.VendorItemRef,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                ) " & _
                    '            "    ) "
                    '' --------------------------------------------
                    '' -- Check Container Details -----------------
                    'strSql &= " Or VH.pRowID in (Select VCD.VesselHdrID From VesselContainerDtl VCD " & _
                    '            "           Left Join GenMSt GM On GM.GenID = '325' And GM.pGenRowID = VCD.ContainerTypeID " & _
                    '            "           Where VCD.VesselHdrID = VH.pRowID " & _
                    '            "               And ( ISNULL(VCD.ContainerNo,'') like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                    Or ISNULL(GM.MainDescr,'')  like '" & Replace(strValue, "'", "''") & "%' " & _
                    '            "                ) " & _
                    '            "    ) "
                    ' --------------------------------------------
                    strSql &= " ) "

            End Select
        End If
        ' -- End Search --------------------------------

        ' -- Selection Criteria ------------------------
        ' Customer
        strSql &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, BOHdr.POType) < 50 Then ISNULL(BOHdr.CustomerID,'') Else ISNULL(BOHdr.CompanyID,'') End)", Trim(arrParamString(81)))

        ' Vendor
        strSql &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, BOHdr.POType) < 20 Or Convert(int, BOHdr.POType) > 50 Then ISNULL(BOHdr.VendorID,'') Else ISNULL(BOHdr.CompanyID,'') End)", Trim(arrParamString(82)))

        ' Season
        strSql &= FrontObject.GetMultiSelectionHelp("BOHdr.SeasonID", Trim(arrParamString(83)))

        'L R
        strSql &= FrontObject.GetMultiSelectionHelp("VH.LRTeamID", Trim(arrParamString(84)))

        'Ship Via
        strSql &= FrontObject.GetMultiSelectionHelp("VH.ShipViaID", Trim(arrParamString(85)))

        'Port of Loading
        strSql &= FrontObject.GetMultiSelectionHelp("VH.PortLoadingID", Trim(arrParamString(86)))

        'Port of Discharge
        strSql &= FrontObject.GetMultiSelectionHelp("VH.PortDischargeID", Trim(arrParamString(87)))
        ' -- End - Selection Criteria ------------------

        '-- End Advance Search ------------------------------------------------------------------
        strSql &= " Order by VH.ETD,ISNULL(BOHdr.BuyerPONo,'') desc "

        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        POVesselListing0282 = ds.Tables(0)
    End Function
#End Region

#Region " LIS_ST - Shipment Tracking Listing "
    Public Function ShipmentTrackingListing() As DataTable
        Dim strSql, strValue As String
        Dim dtRep As DataTable
        strReportName = "Shipment Tracking Listing"

        strQry = " Select Inv.pRowID as _H_pRowID, st.SrNo, st.InvoiceNo, Inv.InvDt as Invoice_Date, st.PONO, st.InvoiceAmt, " & _
            " Inv.GoodRecDt as Goods_Receiving_Date, st.DocumentRecDt, st.ExFactoryDt, st.CargoRecDt, st.StuffingDt, st.BLNo, " & _
            " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Ven.DisplayName,'') as Vendor, " & _
            " st.ActualETD, st.ActualETA, st.BillingDt, st.DocSentToCustomer, st.VendorPaymentRecDt, st.DocCourierNo, st.CourierCompanyName, " & _
            " ISNULL(AssoAddShip.DisplayName,'') as Ship_To, ISNULL(AssoAddBill.DisplayName,'') as Bill_To, " & _
            " ISNULL(gd.MainDescr, '') Ship_Via, ISNULL(st.PlanningNo,'') As PlanningNo, ISNULL(st.Remarks,'') As Remarks, " & _
            " ISNULL(gdPort.MainDescr,'') PortOfLoading, IsNulL(GenD.MainDescr,'') As Port_of_Discharge, " & _
            " ISNULL(lrST.UserName,'') as L_R, ISNULL(st.SampleNo,'') As SampleNo, " & _
            " Inv.PaymentDueDt As Payment_Due_Date, ISNULL(gdStage.MainDescr,'') As Stage, " & _
            " " & _
            " stp.CBM, stp.CartonCount, ISNULL(gdContainer.MainDescr,'') As ContainerType, stp.ContainerNo, um.UserName As RecUser, Addum.UserName As RecAddUser, " & _
            " st.recDt, st.recAddDt " & _
            " From ShipmentTracking st " & _
            " Left Join ShipmentTracking_Packing stp on stp.ShipmentTrackingID = st.pRowID " & _
            " Left Join InvoiceHdr Inv on Inv.pRowID = st.InvoiceID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = st.CustomerID " & _
            " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = Inv.ShipTo " & _
            " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = Inv.BillTo " & _
            " Left Join SubTeamHeader lrST on lrST.pRowID = Inv.LRID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = st.VendorID " & _
            " Left Join GenMst GenD On GenD.pGenRowID = Inv.PortofDischarge " & _
            " Left Join UserMaster um On um.pUserID = st.recUser " & _
            " Left Join GenMst GenC On GenC.pGenRowID = Inv.CurrencyID " & _
            " Left join GenMst gd On gd.pGenRowID = Inv.ShipVia " & _
            " Left join GenMst gship On gship.pGenRowID = Inv.ShipTo " & _
            " Left join GenMst gbill On gbill.pGenRowID = Inv.BillTo " & _
            " Left Join UserMaster Addum On Addum.pUserID = st.recAddUser " & _
            " Left Join VesselAWBDtl awb On awb.pRowID = Inv.AWBNo " & _
            " Left Join VesselHeader vsl On vsl.pRowID = awb.VesselHdrID " & _
            " Left Join GenMst gdStage on gdStage.pGenRowID = st.StageID " & _
            " Left Join GenMst gdPort on gdPort.pGenRowID = st.PortOfLoadingID " & _
            " Left Join GenMst gdContainer on gdContainer.pGenRowID = stp.ContainerTypeID " & _
            " Where 1=1 "

        ' ==============================================================================================

        
        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 98, 99             ' 1 - Invoice Date; 2 - Good Receiving Date; 3 - Document Receiving; 4 - Ex-factory Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "st.recAddDt", IIf(Val(arrParamString(24)) = 98, "st.recDt", IIf(Val(arrParamString(24)) = 4, "st.ExFactoryDt", IIf(Val(arrParamString(24)) = 3, "st.DocumentRecDt", IIf(Val(arrParamString(24)) = 2, "st.CargoRecDt", "Inv.InvDt")))))
                strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 21, 22, 23, 24, 25             ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In-store; 25 - AWB/BL Date
                strValue = IIf(Val(arrParamString(24)) = 25, "st.ActualETD", IIf(Val(arrParamString(24)) = 24, "st.ActualETA", IIf(Val(arrParamString(24)) = 23, "st.ActualETD", IIf(Val(arrParamString(24)) = 22, "st.ActualETA", "st.ActualETD"))))
                strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "


            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Stage -----------------------------------------------
        If (arrParamString(28) <> "") Then
            strQry &= " And st.StageID = '" & Trim(arrParamString(28)) & "' "
        End If

        ' --------------------------------------------------------

        ' -- Status ----------------------------------------------
        Select Case Val(arrParamString(27))
            Case 0         ' Open (Not sailed out)
                strQry &= " And ((Inv.Status = '00' And Inv.AWBNo is null) Or ISNULL(st.InvoiceID,'') = '') And st.IsProcessed = 0 "
            Case 1         ' Open (Not sailed out)
                strQry &= " And (Inv.Status = '00' And Inv.AWBNo is null) And st.IsProcessed = 0 "
            Case 2        ' Not Available in system
                strQry &= " And st.InvoiceID is null And st.IsProcessed = 0 "
            Case 3        ' Sailed Out
                strQry &= " And Inv.AWBNo is not null "
            Case 4        ' Closed
                strQry &= " And st.IsProcessed = 1 And st.InvoiceID is null "
            Case Else        'All
                ' DO Nothing
        End Select
        ' -- End - Status ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        If Trim(arrParamString(81)) <> "" Then strQry &= " And (Case When Convert(int, Inv.POType) < 50 Then ISNULL(Inv.CustomerID,'') Else ISNULL(Inv.CompanyID,'') End) " & _
            " " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And (Case When Convert(int, Inv.POType) < 20 Or Convert(int, Inv.POType) > 50 Then ISNULL(Inv.VendorID,'') Else ISNULL(Inv.CompanyID,'') End) " & _
            " " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
        If Trim(arrParamString(83)) <> "" Then strQry &= " And st.PortofLoadingID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
        If Trim(arrParamString(84)) <> "" Then strQry &= " And Inv.PortofDischarge " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
        If Trim(arrParamString(85)) <> "" Then strQry &= " And Inv.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")
        If Trim(arrParamString(86)) <> "" Then strQry &= " And Inv.ShipVia " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
        ' -- End - Selection Criteria ----------------------------
        ' ==============================================================================================

        'Order By
        strSql &= " Order By st.SrNo"
        ds = CommonFxn.GetData(strQry)
        dtRep = ds.Tables(0)
        ' =====================================================================================================

        ShipmentTrackingListing = dtRep
    End Function
#End Region

#Region " Modification Log Report - Shipment Tracking "
    Public Function ModificationLog_ShipmentTracking() As DataTable
        Dim strSql, strPOTypes As String

        strReportName = "Selection Criteria - Shipment Tracking Modification Log"

        ' == Base Query ================================================================================
        strSql = " Select ModLog.ContextType As _h_ContextType, " & _
            " ISNULL(um.pUserID,'') as _h_ModifiedByID, ISNULL(Cust.pRowID,'') as _h_CustomerID, " & _
            " ISNULL(Ven.pRowID,'') as _h_VendorID, st.InvoiceNo, " & _
            " ModLog.ChangeDescr As Modification_made, um.UserName As Modified_by, ModLog.recDt As Modified_on,  " & _
            " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(umLR.UserName,'') as L_R " & _
            " From ModLog " & _
            " Inner Join UserMaster um on um.pUserID = ModLog.recUser " & _
            " Inner Join ShipmentTracking st on st.pRowID = ModLog.ContextID " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = st.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = st.VendorID " & _
            " Left Join InvoiceHdr iHdr on iHdr.pRowID = st.InvoiceID " & _
            " Left Join SubTeamHeader umLR on umLR.pRowID = iHdr.LRID " & _
            " Where ModLog.ContextTable = 'ShipmentTracking' "

        strSql &= " UNION ALL "

        strSql &= " Select ModLog.ContextType As _h_ContextType, " & _
        " ISNULL(um.pUserID,'') as _h_ModifiedByID, ISNULL(Cust.pRowID,'') as _h_CustomerID, " & _
        " ISNULL(Ven.pRowID,'') as _h_VendorID, st.InvoiceNo, " & _
        " ModLog.ChangeDescr As Modification_made, um.UserName As Modified_by, ModLog.recDt As Modified_on,  " & _
        " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(umLR.UserName,'') as L_R " & _
        " From ModLog " & _
        " Inner Join UserMaster um on um.pUserID = ModLog.recUser " & _
        " Inner Join ShipmentTracking_Packing stp on stp.pRowID = ModLog.ContextID " & _
        " Inner Join ShipmentTracking st on st.pRowID = stp.ShipmentTrackingID " & _
        " Inner Join AssoHeader Cust On Cust.pRowID = st.CustomerID " & _
        " Inner Join AssoHeader Ven On Ven.pRowID = st.VendorID " & _
        " Left Join InvoiceHdr iHdr on iHdr.pRowID = st.InvoiceID " & _
        " Left Join SubTeamHeader umLR on umLR.pRowID = iHdr.LRID " & _
        " Where ModLog.ContextTable = 'ShipmentTracking_Packing' "


        ' ==============================================================================================

        strSql = " Select * From ( " & strSql & " ) tbl  Where 1=1 "

        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1           ' 1 - Modification Date
                strSql &= " And tbl.Modified_on >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                                   " And DateAdd(d, -1, tbl.Modified_on) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Customer
        strSql &= FrontObject.GetMultiSelectionHelp("tbl._h_CustomerID", Trim(arrParamString(81)))

        ' Vendor
        strSql &= FrontObject.GetMultiSelectionHelp("tbl._h_VendorID", Trim(arrParamString(82)))

        ' Team; MR; QR; LR; QPA
        strSql &= FrontObject.GetMultiSelectionHelp("tbl._h_LRID", Trim(arrParamString(88)))
        
        'User, Change Type
        strSql &= FrontObject.GetMultiSelectionHelp("tbl._h_ModifiedByID", Trim(arrParamString(90)))
        strSql &= FrontObject.GetMultiSelectionHelp("Convert(int,tbl._h_ContextType)", Trim(arrParamString(91)))

        If Trim(arrParamString(47)) <> "" Then strSql &= "And tbl.InvoiceNo like '%" & Trim(arrParamString(47)) & "%' "

        strSql &= " Order by Modified_on desc "

        ds = CommonFxn.GetData(strSql)
        ModificationLog_ShipmentTracking = ds.Tables(0)
    End Function
#End Region

End Class
