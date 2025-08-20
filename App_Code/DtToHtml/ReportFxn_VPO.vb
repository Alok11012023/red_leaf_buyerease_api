Partial Public Class ReportFxn

#Region " Generate - VPO_Listing"
    Public Function VPOListing(ByVal strVPOTypeID As String, Optional ByVal blnPending As Boolean = False) As DataTable
        Dim strSql, sSelect, sJoin, strValue, strCaptionMainID, VStatus As String
        Dim intNewStatus As Integer
        Dim IsVPOApprovalEnabled As Boolean

        strCaptionMainID = IIf(strVPOTypeID = "01", "32", IIf(strVPOTypeID = "11", "34", IIf(strVPOTypeID = "31", "36", "38")))

        IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & strCaptionMainID & "~08")) > 0
        VStatus = IIf(IsVPOApprovalEnabled, "70", "20")
        IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & strCaptionMainID & "~08")) > 0
        blnShowCommercialInfo = CommonFxn.GetOption(IIf(strVPOTypeID = "01", "302041", IIf(strVPOTypeID = "11", "302044", IIf(strVPOTypeID = "31", "302046", "302048"))) & "011") _
                Or Not CommonFxn.GetOption(IIf(strVPOTypeID = "01", "302041", IIf(strVPOTypeID = "11", "302044", IIf(strVPOTypeID = "31", "302046", "302048"))) & "044")

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Color_'").Length > 0 Then ' Color
            sSelect &= " ISNULL(gdHdrClr.MainDescr,'') As Color_,"
            sJoin &= " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID =" & IIf(strVPOTypeID = "31", "VOut.ColorID ", "VPODtl.ColorID ") & " And gdHdrClr.GenID = '010' "
        Else
            sSelect &= "'' As Color, "
        End If
        If dtUserColumnName.Select("FieldName='Size_'").Length > 0 Then ' Size
            sSelect &= " ISNULL(Size.SizeGroupDescr,'') As Size_,"
            sJoin &= " Left Join GenSizeGroupMst Size On Size.pRowID =" & IIf(strVPOTypeID = "31", "VOut.SizeID ", "VPODtl.SizeID ") & " "
        Else
            sSelect &= "'' As Size_, "
        End If
        If dtUserColumnName.Select("FieldName='Unit'").Length > 0 Then ' Unit
            sSelect &= " Unit = (Case ISNULL(gdUnit.Abbrv,'') When '' Then ISNULL(gdUnit.MainDescr,'') Else ISNULL(gdUnit.Abbrv,'') End), "
            sJoin &= " Left JOIN GenMst gdUnit On gdUnit.pGenRowID = VPODtl.Unit "
        Else
            sSelect &= "'' As Unit, "
        End If
        If dtUserColumnName.Select("FieldName='Issue_From'").Length > 0 Then ' Issue Store
            sSelect &= " gdIssueStore.MainDescr As Issue_From, "
            sJoin &= " Left Join GenMst gdIssueStore On gdIssueStore.pGenRowID =" & IIf(strVPOTypeID = "31", "VPOInputMaterialDtl.IssueFrom", IIf(strVPOTypeID = "31", "VPORM.IssuePlaceID ", "VPODtl.IssueFrom ")) & " And gdIssueStore.GenID = '445' "
        Else
            sSelect &= "'' As Issue_From, "
        End If
        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then ' Comments
            sSelect &= "Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '87' And c1.ContextID = VPO.pRowID) ) " & _
                    "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
                    "       )) " & _
                    " + ' of ' + " & _
                    " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '87' And c1.ContextID = VPO.pRowID)) " & _
                    "       )) + ' Unread' as Comments_, "
        Else
            sSelect &= "0 As Comments_, "
        End If

        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then ' Enclosures
            sSelect &= "Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
                "                           Where (e1.ContextType = '87' And e1.ContextID = VPO.pRowID) " & _
                "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            sSelect &= "0 As Enclosures_, "
        End If
        If strVPOTypeID = "01" AndAlso dtUserColumnName.Select("FieldName='Purch_Unit'").Length > 0 Then ' Purchase Unit
            sSelect &= " Purch_Unit = (Case ISNULL(gdPurchUnit.Abbrv,'') When '' Then ISNULL(gdPurchUnit.MainDescr,'') Else ISNULL(gdPurchUnit.Abbrv,'') End), "
            sJoin &= " Left JOIN GenMst gdPurchUnit On gdPurchUnit.pGenRowID = VPODtl.PurUnit "
        Else
            sSelect &= "'' As Purch_Unit, "
        End If

        ' ==============================================================================================

        ' == Base Query ================================================================================
        strSql = " Select Distinct * " & _
            " " & IIf(strVPOTypeID = "11", ",Process_Loss_Per = (Case When CompleteVPO.IssuedQty > 0 Then (CompleteVPO.IssuedQty - CompleteVPO.ReceivedQty) / CompleteVPO.IssuedQty * 100 Else 0 End) ", "") & _
            "   From ( " & _
            " Select VPO.pRowID As _H_VPOID, ISNULL(VPODtl.pRowID,'') As _H_DtlID, VPO.VPOTypeID, ISNULL(VPO.IIVPONo,'') As IIVPONo_ , " & _
            " ISNULL(Co.DisplayName,'') As Company_, VPODate As Order_Date, ISNULL(gdDelvPlace.MainDescr,'') As Del_Place, " & _
            " ISNULL(mm.CategoryDs,'') As Material_Category, ISNULL(mmBaseMat.ItemDescr,'') As Base_Material_, " & _
            " ISNULL(ac.DisplayName,'') As Vendor_Contact_Person,VPO.Status As VStatus, " & _
            " Status = (Case VPO.Status" & _
            "           When '50' Then 'Cancel' When '65' Then 'Close' When '20' Then 'Ready' When '70' Then 'Approved' Else 'In-progress' " & _
            "       End), " & _
            " ISNULL(VPO.VPORemark,'') As VPO_Remarks, '' As Process_Activity, " & _
            " ISNULL(gdPActivity.MainDescr,'') As Production_Activity, " & _
            " ISNULL(VPO.CancelReason,'') As Cancel_Reason, ISNULL(mm.ItemDescr,'') As Item_Description, " & _
            " VPO.recAddDt As Created_On, ISNULL(VPODtl.Remarks,'') As Item_Remarks, " & _
            " Currency = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
            " ISNULL(um.UserName,'') As Modified_by, VPO.recDt As Modified_on ," & _
            " ISNULL(umAdd.UserName,'') As Created_By," & _
            " " & sSelect
        If blnShowCommercialInfo Then
            strSql &= " VPO.DelvDate as Delivery_Date, "
        Else
            strSql &= " 0 As Price_per_unit, 0 As Order_Value, " & _
                    " Convert(datetime, null) As Delivery_Date,  "
        End If
        strSql &= " " & IIf(strVPOTypeID = "36", "Ven.MainDescr As Vendor", "Ven.DisplayName As Vendor")

        ' Changes as Status is 70 For Approved POs for Supplier On 16-May-2015 By Amit Tiwari
        If strVPOTypeID = "01" Then
            intNewStatus = Val(arrParamString(26))
            strSql &= " ,Isnull (( Select " & _
               " (Case When Sum((Case When Isnull(ChlQty,0)=Isnull(VPOQty,0) Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) = 0  " & _
               " Then 2 When Sum((Case When  Isnull(V_RowID,'')<>'' Then 1 Else 0 End)) > Sum((Case When ChlQty=VPOQty Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) Then 1 Else 0 End) As Result " & _
               " From " & _
               " (Select VPOHdrID,Isnull(Dtl.pRowID,'') As V_RowID,Isnull(Dtl.OrderQty,0) As VPOQty, " & _
               " Isnull((Select Sum(Isnull(CPDtl.AcceptedQty,0)) from ChallanPODtl CPDtl  " & _
               " inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDTLID  " & _
               " inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID  " & _
               " Where Isnull(CPDtl.VPOItemDtlID,'') = Dtl.pRowID  And CHdr.Status='70' And Chdr.TrxType = '11' ),0) As ChlQty " & _
               " from VPOItemDtl Dtl  " & _
               " )  As Temp Where VPOHdrID = VPO.pRowID " & _
               "  " & _
               " ),0) As 'CompleteStatus' "
             

            ' This case is only applicable when Material is Issued For Processor Only On 16-May-2015 By Amit Tiwari
        ElseIf strVPOTypeID = "11" AndAlso (Trim(arrParamString(26)) = "0" Or Trim(arrParamString(26)) = "1" Or Trim(arrParamString(26)) = "2") Then
            intNewStatus = Val(arrParamString(26))
            strSql &= " ,Isnull (( Select " & _
               " (Case When Sum((Case When Isnull(ChlQty,0)=Isnull(VPOQty,0) Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) = 0 " & _
               " Then 2 When Sum((Case When  Isnull(V_RowID,'')<>'' Then 1 Else 0 End)) > Sum((Case When ChlQty=VPOQty Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) Then 1 Else 0 End) As Result " & _
               " From " & _
               " (Select Dtl.VPOHdrID,Isnull(VRM.pRowID,'') As V_RowID,Isnull(VRM.IssueQty,0) As VPOQty, " & _
               " Isnull((Select Sum(Isnull(CPDtl.Qty,0)) from ChallanPODtl CPDtl " & _
               " Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDTLID " & _
               " Inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID " & _
               " Where Isnull(CPDtl.VPOInputItemDtlID,'') = VRM.pRowID And CHdr.Status='70' And Chdr.TrxType = '23' ),0) As ChlQty " & _
               " from VPORawMaterial VRM " & _
               " Inner Join VPOItemDtl Dtl On Dtl.pRowID = VRM.VPOItemDtlID " & _
               " )  As Temp Where VPOHdrID = VPO.pRowID " & _
               "  " & _
               " ),0) As 'CompleteStatus' "

            ' This case is only applicable when Material is Received For Processor Only On 16-May-2015 By Amit Tiwari
        ElseIf strVPOTypeID = "11" AndAlso (Trim(arrParamString(26)) = "3" Or Trim(arrParamString(26)) = "4" Or Trim(arrParamString(26)) = "5") Then
            intNewStatus = IIf(Val(arrParamString(26)) = 3, 2, IIf(Val(arrParamString(26)) = 4, 1, 0))
            strSql &= " ,Isnull (( Select " & _
               " (Case When Sum((Case When Isnull(ChlQty,0)=Isnull(VPOQty,0) Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) = 0 " & _
               " Then 2 When Sum((Case When  Isnull(V_RowID,'')<>'' Then 1 Else 0 End)) > Sum((Case When ChlQty=VPOQty Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) Then 1 Else 0 End) As Result " & _
               " From " & _
               " (Select Dtl.VPOHdrID, Isnull(Dtl.pRowID,'') As V_RowID, Isnull(Dtl.OrderQty,0) As VPOQty,  " & _
               " Isnull((Select Sum(Isnull(CPDtl.AcceptedQty,0)) " & _
               " from ChallanPODtl CPDtl  " & _
               " Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDTLID  " & _
               " Inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID  " & _
               " Where Isnull(CPDtl.VPOItemDtlID,'') = Dtl.pRowID  And CHdr.Status='70' And Chdr.TrxType = '13' ),0) As ChlQty  " & _
               " from VPOItemDtl Dtl " & _
               " )  As Temp Where VPOHdrID = VPO.pRowID " & _
               "  " & _
               " ),0) As 'CompleteStatus' "

        Else
            If (strVPOTypeID = "31" Or strVPOTypeID = "36") AndAlso (Trim(arrParamString(26)) = "0" Or Trim(arrParamString(26)) = "1" Or Trim(arrParamString(26)) = "2") Then
                ' This case is only applicable when Material is Issued For Jobworker Only On 16-May-2015 By Amit Tiwari
                intNewStatus = Val(arrParamString(26))
                strSql &= " ,Isnull (( Select " & _
                   " (Case When Sum((Case When Isnull(ChlQty,0)=Isnull(VPOQty,0) Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) = 0 " & _
                   " Then 2 When Sum((Case When  Isnull(V_RowID,'')<>'' Then 1 Else 0 End)) > Sum((Case When ChlQty=VPOQty Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) Then 1 Else 0 End) As Result " & _
                   " From " & _
                   " (Select Ref.VPOHdrID,Isnull(VIM.pRowID,'') As V_RowID,Isnull(VIM.Qty,0) As VPOQty, " & _
                   " Isnull((Select Sum(Isnull(CPDtl.Qty,0)) from ChallanPODtl CPDtl " & _
                   " Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDTLID " & _
                   " Inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID " & _
                   " Where Isnull(CPDtl.VPOItemDtlID,'') = VIM.pRowID And CHdr.Status='70' And Chdr.TrxType = '24' ),0) As ChlQty " & _
                   " from VPOInputMaterialDtl VIM " & _
                   " Left Join VPOMRPRef Ref On Ref.pRowID = VIM.VPOMRPRefID " & _
                   " )  As Temp Where VPOHdrID = VPO.pRowID " & _
                   "  " & _
                   " ),0) As 'CompleteStatus' "
            ElseIf (strVPOTypeID = "31" Or strVPOTypeID = "36") Then
                ' This case is only applicable when Material is Received For Jobworker Only On 16-May-2015 By Amit Tiwari
                intNewStatus = IIf(Val(arrParamString(26)) = 3, 2, IIf(Val(arrParamString(26)) = 4, 1, 0))
                strSql &= " ,Isnull (( Select " & _
                   " (Case When Sum((Case When Isnull(ChlQty,0)=Isnull(VPOQty,0) Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) = 0 " & _
                   " Then 2 When Sum((Case When  Isnull(V_RowID,'')<>'' Then 1 Else 0 End)) > Sum((Case When ChlQty=VPOQty Then 1 When Isnull(ChlQty,0)<Isnull(VPOQty,0) And Isnull(ChlQty,0)>0 Then 0.5 Else 0 End)) Then 1 Else 0 End) As Result " & _
                   " From " & _
                   " (Select VOM.VPOHdrID, Isnull(VOM.pRowID,'') As V_RowID, Isnull(VOM.Qty,0) As VPOQty, " & _
                   " Isnull((Select Sum(Isnull(CPDtl.AcceptedQty,0)) " & _
                   " from ChallanPODtl CPDtl " & _
                   " Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDTLID " & _
                   " Inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID " & _
                   " Where Isnull(CPDtl.VPOInputItemDtlID,'') = VOM.pRowID  And CHdr.Status='70' And Chdr.TrxType = '14' ),0) As ChlQty " & _
                   " from VPOOutputMaterialDtl VOM " & _
                   " Left Join VPOMRPRef Ref On Ref.pRowID = VOM.VPOMRPRefID " & _
                   " )  As Temp Where VPOHdrID = VPO.pRowID " & _
                   "  " & _
                   " ),0) As 'CompleteStatus'  "
            End If

        End If
        'Received Qty Start
        If strVPOTypeID = "01" Then
            strSql &= " ,Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') " & _
               "Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') " & _
               "Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='11'  And CHdr.Status='70' " & _
               "),0) As ReceivedQty " & _
               " ,Isnull(VpoInvoiceHdr.InvoiceNo,'') as Bill_NO,Isnull(VpoInvoicePoDtl.InvoicePrice,0) as Bill_Amt,VpoInvoiceHdr.InvoiceDate as Bill_Date, " & _
               " Isnull(VPODtl.OrderQty,0) as Order_Quantity,Isnull(VPODtl.TAmount,0) as Order_Value, " & _
               " Isnull(PoHdr.BuyerPoNo,'') as Buyer_Po_No,Isnull(PoItemHdr.CustomerItemDescr,'') as Customer_Ref_No,Isnull(ItemMst.ItemDescr,'') as Customer_Item_Descr, " & _
               " Isnull((Select top 1 Isnull(PaymentNo,'') from PaymentDetails Inner Join PaymentDetailRcptDtl on PaymentDetailRcptDtl.PaymentDetailID=PaymentDetails.pRowId where PaymentDetailRcptDtl.VpoInvoiceHdrID=VpoInvoiceHdr.pRowId),'') as Payment_No,(Case when Isnull((Select Count(pRowId) from PaymentDetailRcptDtl where PaymentDetailRcptDtl.VpoInvoiceHdrID=VpoInvoiceHdr.pRowId),0)>0 then 'Paid' else 'unpaid' end) as Payment_Status, " & _
               " Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='36'  ),0) As Returned_QTY, " & _
               " (Isnull(VPODtl.OrderQty,0)-Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='11'  And CHdr.Status='70' ),0)) as Balance_To_Receive_Qty, " & _
               " (Case when Isnull(VPODtl.TAmount,0)>0 then (Isnull(VPODtl.OrderQty,0)-Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='11'  And CHdr.Status='70' ),0))*(Isnull(VPODtl.TAmount,0)/Isnull(VPODtl.OrderQty,0)) else 0 end) as Balance_To_Receive_Value," & _
               " Isnull((Select Sum(ActualPaidAmt) from  PaymentDetailRcptDtl where PaymentDetailRcptDtl.VpoInvoiceHdrID=VpoInvoiceHdr.pRowId),0) as Paid_Value," & _
               " (Isnull(VpoInvoicePoDtl.InvoicePrice,0)-Isnull((Select Sum(ActualPaidAmt) from  PaymentDetailRcptDtl where PaymentDetailRcptDtl.VpoInvoiceHdrID=VpoInvoiceHdr.pRowId),0)) as Unpaid_Value , " & _
               " (Case when Isnull(VPODtl.TAmount,0)>0 then (Isnull(VPODtl.TAmount,0)/Isnull(VPODtl.OrderQty,0)) else 0 end) as Price_Per_Unit, " & _
               " ISNULL((Select Sum(Isnull(Ref1.MaterialQty,0)) From VPOMRPRef Ref1 Where Ref1.VPOItemDtlID = VPODtl.pRowID),0) As MRPQty, " & _
               " ISNULL((Select Max(Isnull(Ref1.Rate,0)) From VPOMRPRef Ref1 Where Ref1.VPOItemDtlID = VPODtl.pRowID),0) As MRPRate "

        ElseIf strVPOTypeID = "11" Then
            strSql &= ",IsNull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') " & _
               "Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') " & _
               "Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='13' And CHdr.Status='70' " & _
               "),0) As ReceivedQty,VPORM.IssueDate as  Issue_Date, " & _
               " Isnull(VpoInvoiceHdr.InvoiceNo,'') as Bill_NO,Isnull(VPOInvoicePODtl.InvoicePrice,0) as Bill_Amt,VpoInvoiceHdr.InvoiceDate as Bill_Date, " & _
               " Isnull(PoHdr.BuyerPoNo,Isnull(PoHdr.IIPoNo,'')) as Buyer_Po_No,Isnull(PoItemHdr.CustomerItemDescr,'') as Customer_Ref_No,Isnull(ItemMst.ItemDescr,'') as Customer_Item_Descr, " & _
               " Isnull((Select top 1 Isnull(PaymentNo,'') from PaymentDetails Inner Join PaymentDetailRcptDtl on PaymentDetailRcptDtl.PaymentDetailID=PaymentDetails.pRowId where PaymentDetailRcptDtl.VpoInvoiceHdrID=VpoInvoiceHdr.pRowId),'') as Payment_No,(Case when Isnull((Select Count(pRowId) from PaymentDetailRcptDtl where PaymentDetailRcptDtl.VpoInvoiceHdrID=VpoInvoiceHdr.pRowId),0)>0 then 'Paid' else 'unpaid' end) as Payment_Status, " & _
               " (Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='13' And CHdr.Status='70' ),0)*Isnull(VPODtl.ItemPrice,0)) As Received_QTY_Value, " & _
               " Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='53' And CHdr.Status='70' ),0) As Returned_QTY, " & _
               " (Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='53' And CHdr.Status='70' ),0)*Isnull(VPODtl.ItemPrice,0)) As Returned_QTY_Value, " & _
               " (Select Max(CHdr.TrxDt)  from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='53' And CHdr.Status='70')  As Return_Date, " & _
               " Isnull(VPORM.IssueQty,0) as Issue_Qty,(Isnull(VPORM.IssueQty,0)*Isnull(VPORM.QtyCalValue,0)) as Issue_Qty_Value_Old, " & _
               " ISNULL((Select Sum(ISNULL(pro.TotalValue,0)) From VPOItemProcess pro Where pro.VPORawMatID = VPORM.pRowID),0) As Issue_Qty_Value," & _
               " Isnull((Select ItemDescr from vwMaterialMst where pRowID=VPORM.RMaterialID),'') as Issue_Material, " & _
               " Isnull(VPODtl.OrderQty,0) as Order_Quantity,Isnull(VPODtl.TAmount,0) as Order_Value, " & _
               " (Case when Isnull(VPODtl.TAmount,0)>0 then (Isnull(VPODtl.TAmount,0)/Isnull(VPODtl.OrderQty,0)) else 0 end) as Price_Per_Unit, " & _
               " 0 as Process_Loss_Calculation,0 as Process_Loss_Qty , /*0 as Process_Loss_Per,*/ " & _
               " " & _
               " Isnull((Select Sum(Isnull(CPDTL.Qty,0)) As IsRef from ChallanPODTL CPDTL  " & _
               " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') " & _
               " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  " & _
               " Inner Join VPORawMaterial TRW on TRW.pRowID=Isnull(CPDTL.VPOInputItemDTLID,'') " & _
               " Where  CHdr.TrxType='23'  And CHdr.Status='70' And TRW.VPOItemDtlID=VPODtl.pRowID),0) As IssuedQty,  " & _
               " " & _
               " (Isnull(VPODtl.OrderQty,0)-Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='13' And CHdr.Status='70' ),0)) as Balance_To_Receive_Qty, " & _
               " (Case when Isnull(VPODtl.TAmount,0)>0 then (Isnull(VPODtl.TAmount,0)/Isnull(VPODtl.OrderQty,0))*(Isnull(VPODtl.OrderQty,0)-Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) As IsRef from ChallanPODTL CPDTL Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') Where VDTL.pRowID=VPODtl.pRowID And CHdr.TrxType='13' And CHdr.Status='70' ),0)) else 0 end) as Balance_To_Receive_Value, " & _
               " ISNULL((Select Sum(Isnull(Ref1.MaterialQty,0)) From VPOMRPRef Ref1 Where Ref1.VPOItemDtlID = VPODtl.pRowID),0) As MRPQty, " & _
               " ISNULL((Select Max(Isnull(Ref1.Rate,0)) From VPOMRPRef Ref1 Where Ref1.VPOItemDtlID = VPODtl.pRowID),0) As MRPRate "

        ElseIf strVPOTypeID = "31" Or strVPOTypeID = "36" Then
            strSql &= " ,Isnull(VOut.Qty,0) as Order_Quantity, Isnull(InvPOHdr.InvoiceNo,'') as Bill_NO,Isnull(InvPoDtl.InvoicePrice,0) as Bill_Amt,InvPOHdr.InvoiceDate as Bill_Date," & _
                  " Isnull(PoHdr.BuyerPoNo,Isnull(IIPoNO,'')) as Buyer_Po_No,Isnull(PoItemHdr.CustomerItemRef,'') as Customer_Ref_No,Isnull(ItemMst.ItemDescr,'') as Customer_Item_Descr, " & _
                  " Isnull((Select top 1 Isnull(PaymentNo,'') from PaymentDetails Inner Join PaymentDetailRcptDtl on PaymentDetailRcptDtl.PaymentDetailID=PaymentDetails.pRowId where PaymentDetailRcptDtl.VpoInvoiceHdrID=InvPOHdr.pRowID),'') as Payment_No,Payment_Status=(Case when (Select Isnull(Count(pRowID),0) from PaymentDetailRcptDtl where PaymentDetailRcptDtl.VpoInvoiceHdrID=InvPOHdr.pRowID)>0 then 'Paid' else 'unpaid' end), " & _
                  " Isnull((Select ChallanDtl.AcceptedQty from ChallanPodtl Inner Join ChallanDtl on ChallanDtl.pRowId=ChallanPodtl.ChallanDtlID Inner Join ChallanHdr on ChallanHdr.pRowId=ChallanDtl.ChallanHDrId " & _
                  " where TrxType=14 and ChallanPodtl.VpoItemDtlID=VOut.pRowID),0) as ReceivedQty, " & _
                  " Isnull((Select ChallanDtl.AcceptedQty from ChallanPodtl Inner Join ChallanDtl on ChallanDtl.pRowId=ChallanPodtl.ChallanDtlID Inner Join ChallanHdr on ChallanHdr.pRowId=ChallanDtl.ChallanHDrId " & _
                  " where TrxType=14 and ChallanPodtl.VpoItemDtlID=VOut.pRowID),0)*Isnull(PoMrpCostSheet.Rate,0) as Received_QTY_Value, " & _
                  " Isnull((Select ChallanDtl.AcceptedQty from ChallanPodtl Inner Join ChallanDtl on ChallanDtl.pRowId=ChallanPodtl.ChallanDtlID Inner Join ChallanHdr on ChallanHdr.pRowId=ChallanDtl.ChallanHDrId " & _
                  " where TrxType=54 and ChallanPodtl.VpoItemDtlID=VOut.pRowID),0) as Returned_QTY , " & _
                  " Isnull((Select ChallanDtl.AcceptedQty from ChallanPodtl Inner Join ChallanDtl on ChallanDtl.pRowId=ChallanPodtl.ChallanDtlID Inner Join ChallanHdr on ChallanHdr.pRowId=ChallanDtl.ChallanHDrId " & _
                  " where TrxType=54 and ChallanPodtl.VpoItemDtlID=VOut.pRowID),0)*Isnull(PoMrpCostSheet.Rate,0) as Returned_QTY_Value, " & _
                  " (Select Max(ChallanHdr.TrxDt) from ChallanPodtl Inner Join ChallanDtl on ChallanDtl.pRowId=ChallanPodtl.ChallanDtlID Inner Join ChallanHdr on ChallanHdr.pRowId=ChallanDtl.ChallanHDrId " & _
                  " where TrxType=54 and ChallanPodtl.VpoItemDtlID=VOut.pRowID) as Return_Date,(Isnull(VOut.Qty,0)-Isnull((Select ChallanDtl.AcceptedQty from ChallanPodtl Inner Join ChallanDtl on ChallanDtl.pRowId=ChallanPodtl.ChallanDtlID Inner Join ChallanHdr on ChallanHdr.pRowId=ChallanDtl.ChallanHDrId " & _
                  " where TrxType=14 and ChallanPodtl.VpoItemDtlID=VOut.pRowID),0)) as Balance_To_Receive_Qty,(Isnull(VOut.Qty,0)*Isnull(PoMrpCostSheet.Rate,0)) as Order_Value, " & _
                  " Isnull(VPoMrpRef.Rate,0) as Price_Per_Unit, " & _
                  " ((Isnull(VOut.Qty,0)-Isnull((Select ChallanDtl.AcceptedQty from ChallanPodtl Inner Join ChallanDtl on ChallanDtl.pRowId=ChallanPodtl.ChallanDtlID Inner Join ChallanHdr on ChallanHdr.pRowId=ChallanDtl.ChallanHDrId " & _
                  " where TrxType=14 and ChallanPodtl.VpoItemDtlID=VOut.pRowID),0))*Isnull(PoMrpCostSheet.Rate,0)) as Balance_To_Receive_Value, " & _
                  " (Case When Isnull(VPOInputMaterialDtl.numVal1,0)=0 then (Select Isnull(ItemDescr,'') from vwMaterialMst where pRowId=VPOInputMaterialDtl.MaterialID) else (Select Isnull(ItemDescr,'') from ItemMst where pRowId=VPOInputMaterialDtl.MaterialID) End) as Issue_Material , " & _
                  " (Select Trxdt from ChallanHdr Inner Join ChallanDtl on ChallanDtl.ChallanHdrId=ChallanHdr.prowID Inner Join ChallanPoDtl on ChallanPoDtl.ChallanDtlId=ChallanDtl.pRowId " & _
                  " Where challanHdr.TrxType='24' and ChallanPoDtl.vpoItemdtlId=VPOInputMaterialDtl.pRowId) as Issue_Date, Isnull(VPOMRPRef.JWO_MRPRate,0) As MRPRate "

        End If
        'Received Qty End

        strSql &= " From VPOHdr VPO " & _
            " Left Join VPOItemDtl VPODtl On VPODtl.VPOHdrID = VPO.pRowID "
        Select Case strVPOTypeID
            Case "01"
                strSql &= " Left Join VpoInvoicePoDtl on VpoInvoicePoDtl.VpoItemDtlId=VPODtl.pRowID and VpoInvoicePoDtl.VpoHdrId=VPO.pRowID " & _
                          " Left Join VpoInvoiceHdr on VpoInvoiceHdr.pRowId=VpoInvoicePoDtl.InvoiceHdrId and Ordertype='01' " & _
                          " Left Join VPoMrpRef on VPoMrpRef.VpoItemDtlID=VPODtl.pRowId  " & _
                          " Left Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                          " Left Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                          " Left Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                          " Left Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                          " Left Join PoHdr on PoHdr.prowId=PoItemHdr.POID " & _
                          " Left Join ItemMst on ItemMst.pRowId=poitemDtl.ItemId "
            Case "31", "36"
                strSql &= " Left Join  VPOInvoicePODtl InvPoDtl On InvPoDtl.VPOHdrID=VPO.pRowID " & _
                     " Left Join VpoInvoiceHdr InvPOHdr on InvPoHdr.pRowId=InvPoDtl.InvoiceHdrId  and InvPOHdr.OrderType='" & strVPOTypeID & "' " & _
                     " Left Join  VPOOutputMaterialDtl VOut on Isnull(VOut.pRowID,'')=Isnull(InvPoDtl.VPOItemProcessID,'') or VOut.VpoHdrId=VPO.pRowID " & _
                     " Left Join  VPOMRPRef on VPOMRPRef.pRowID=VOut.VPOMrpRefID " & _
                     " Left Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPOMRPRef.MRPCostSheetID " & _
                     " Left Join PoMrpHDr on PoMrpHDr.pRowID=PoMrpCostSheet.POMRPHdrId " & _
                     " Left Join PoItemDtl on PoItemDtl.pRowID=PoMrpHDr.PoItemDtlID " & _
                     " left Join PoItemHdr on PoitemHdr.pRowID=PoItemDtl.PoItemHdrID " & _
                     " Left Join PoHdr on PoHdr.pRowId=PoItemHdr.POID " & _
                     " Left Join ItemMst on ItemMst.pRowId=PoItemDtl.ItemID " & _
                     " Left Join VPOInputMaterialDtl on VPOInputMaterialDtl.VpoHdrId=VPO.pRowID"
            Case "11"
                strSql &= " Left JOin VPORawMaterial VPORM On VPORM.VpoItemDtlID=VPODtl.pRowID " & _
                   " Left Join VPOInvoicePODtl on VPOInvoicePODtl.VpoItemDtlId=VPODtl.pRowID and VPOInvoicePODtl.VpoHdrId=VPO.pRowID " & _
                   " Left Join VpoInvoiceHdr on VpoInvoiceHdr.pRowId=VPOInvoicePODtl.InvoiceHdrID and VpoInvoiceHdr.ordertype='11' " & _
                   " Left Join VPoMrpRef on VPoMrpRef.VpoItemDtlID=VPODtl.pRowId " & _
                   " Left Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                   " Left Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                   " Left Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                   " Left Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                   " Left Join PoHdr on PoHdr.prowId=PoItemHdr.POID " & _
                   " Left Join ItemMst On ItemMst.pRowId=PoitemDtl.ItemId "
        End Select
        

        strSql &= " Left JOIN AssoHeader Co On Co.pRowID = VPO.CompanyID" & _
            " Left Join UserMaster um On um.pUserID = VPO.recUser " & _
            " Left Join UserMaster umAdd On umAdd.pUserID = VPO.recAddUser " & _
            " Left Join GenMst GenC On GenC.pGenRowID = VPO.CurrencyID " & _
            " Left Join vwMaterialMst mm On mm.pRowID = VPODtl.ItemID " & _
            " Left Join VPOItemDtl VPOBaseMat On VPOBaseMat.pRowID = VPODtl.VPOItemDtlID " & _
            " Left Join vwMaterialMst mmBaseMat On mmBaseMat.pRowID = VPOBaseMat.ItemID " & _
            " Left Join GenMst gdPActivity On gdPActivity.pGenRowID = VPO.PActivity And gdPActivity.GenID = '045' And gdPActivity.numVal3=3 " & _
            " Left Join GenMst gdDelvPlace On gdDelvPlace.pGenRowID = VPO.DelvPlace And gdDelvPlace.GenID = '445' " & _
            " Left Join AssoContact ac On ac.pRowID = VPO.VendorContact " & _
            " " & IIf(strVPOTypeID = "36", " Left JOIN GenMst Ven On Ven.pGenRowID = VPO.VendorID And Ven.GenID='445' And Ven.numVal3=1", _
                      " Left JOIN AssoHeader Ven On Ven.pRowID = VPO.VendorID") & _
            " " & sJoin & _
            " Where VPO.recEnable=1 And VPOTypeID = " & strVPOTypeID

        If blnPending Then
            If strVPOTypeID = "01" Or strVPOTypeID = "11" Then
                strSql &= "And VPODtl.pRowId Not In (Select vpoItemDtlID from challanpodtl where isnull(vpoItemDtlID,'')<>'')"
            Else
                strSql &= "And VPO.pRowId Not In (Select VpoinputItemDtlID from challanpodtl where isnull(VpoinputItemDtlID,'')<>'')"
            End If

        Else
            ' == End - Base Query ========================================================================

            ' == Advance Search ==========================================================================
            ' -- VPO No. ----------------------------------------------
            If Trim(arrParamString(47)) <> "" Then strSql &= " And VPO.IIVPONO like '%" & Replace(Trim(arrParamString(47)), "'", "''") & "%' "
            '---------------------------------------------------------
            ' -- Company ----------------------------------------------
            If Trim(arrParamString(23)) <> "" Then strSql &= " And VPO.CompanyID = '" & Trim(arrParamString(23)) & "' "
            '---------------------------------------------------------
            '------------------------------------- Search Criteria Added By Vinay -------------------------------------------------------------

            ' Payment Ststu
            If strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                If Val(arrParamString(28)) = 1 Then strSql &= " and VOut.pRowID in ( Select Distinct VOut1.pRowID from VPOInvoicePoDtl Inner Join PaymentDetailRcptDtl on PaymentDetailRcptDtl.VpoInvoiceHdrID=VPOInvoicePoDtl.InvoiceHdrID Inner Join VPOOutputMaterialDtl VOut1 on Isnull(VOut1.pRowID,'')=Isnull(VPOInvoicePoDtl.VPOItemProcessID,'') ) "
                If Val(arrParamString(28)) = 2 Then strSql &= " and VOut.pRowID in ( Select Distinct VOut1.pRowID from VPOInvoicePoDtl Inner Join PaymentDetailRcptDtl on PaymentDetailRcptDtl.VpoInvoiceHdrID=VPOInvoicePoDtl.InvoiceHdrID Inner Join VPOOutputMaterialDtl VOut1 on Isnull(VOut1.pRowID,'')=Isnull(VPOInvoicePoDtl.VPOItemProcessID,'') ) "
            Else
                If Val(arrParamString(28)) = 1 Then
                    strSql &= " and VPO.pRowId in (Select Distinct VPoHdrID from VPOInvoicePoDtl Inner Join PaymentDetailRcptDtl on PaymentDetailRcptDtl.VpoInvoiceHdrID=VPOInvoicePoDtl.InvoiceHdrId) " & _
                   " and VPODtl.pRowId in (Select Distinct VPOInvoicePoDtl.VpoItemDtlID from VPOInvoicePoDtl Inner Join PaymentDetailRcptDtl on PaymentDetailRcptDtl.VpoInvoiceHdrID=VPOInvoicePoDtl.InvoiceHdrID) "
                End If
                If Val(arrParamString(28)) = 2 Then strSql &= " and VPODtl.pRowId Not in (Select Distinct VPOInvoicePoDtl.VpoItemDtlID from VPOInvoicePoDtl Inner Join PaymentDetailRcptDtl on PaymentDetailRcptDtl.VpoInvoiceHdrID=VPOInvoicePoDtl.InvoiceHdrID) "

            End If
            
            ' Search 
                If strVPOTypeID = "01" Then
                Select Case Val(arrParamString(30))
                    Case 11 'Buyer Po No
                        strSql &= "  And Upper(PoHdr.buyerPoNO) like Upper('%" & Trim(arrParamString(46)) & "%') "
                        'strSql &= " and (Select Count(VPoMrpRef.VpoItemDtlID) from  VPoMrpRef " & _
                        '  " Inner Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                        '  " Inner Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                        '  " Inner Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                        '  " Inner Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                        '  " Inner Join PoHdr on PoHdr.prowId=PoItemHdr.POID where VPoMrpRef.VpoItemDtlID=VPODtl.pRowID and Upper(PoHdr.buyerPoNO) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 21 ' Customer Ref No
                        strSql &= "  and  Upper(PoItemHdr.CustomerItemRef) like Upper('%" & Trim(arrParamString(46)) & "%')"
                        'strSql &= " and (Select Count(VPoMrpRef.VpoItemDtlID) from  VPoMrpRef " & _
                        '   " Inner Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                        '   " Inner Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                        '   " Inner Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                        '   " Inner Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                        '   " where VPoMrpRef.VpoItemDtlID=VPODtl.pRowID and  Upper(PoItemHdr.CustomerItemRef) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 31 ' Customer Item Descr
                        strSql &= " and  Upper(ItemMst.ItemDescr) like Upper('%" & Trim(arrParamString(46)) & "%')"
                        'strSql &= " and (Select Count(VPoMrpRef.VpoItemDtlID) from  VPoMrpRef " & _
                        '  " Inner Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                        '  " Inner Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                        '  " Inner Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                        '  " Inner Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                        '  " Inner Join ItemMst on ItemMst.pRowId=PoItemdtl.ItemID " & _
                        '  " where VPoMrpRef.VpoItemDtlID=VPODtl.pRowID and  Upper(ItemMst.ItemDescr) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 32 ' MRP Ref no
                        strSql &= " and dbo.RemoveZero(PoMrpHdr.pRowID,3) like '%" & Replace(FrontObject.removeZeros(Trim(arrParamString(46)), 3), "'", "''") & "%' "
                End Select
                ElseIf strVPOTypeID = "11" Then
                Select Case Val(arrParamString(30))
                    Case 9 ' Process
                        strSql &= " and (Select Count(Procc.pGenRowID) from GenMst Procc  On Procc.pGenRowID = VPO.PActivity And " & _
                                " Where Procc.GenID = '045' and Upper(Procc.MainDescr) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 11 'Buyer Po No
                        strSql &= "  and Upper(PoHdr.buyerPoNO) like Upper('%" & Trim(arrParamString(46)) & "%')"
                        'strSql &= " and (Select Count(VPoMrpRef.VpoItemDtlID) from  VPoMrpRef " & _
                        ' " Inner Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                        ' " Inner Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                        ' " Inner Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                        ' " Inner Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                        ' " Inner Join PoHdr on PoHdr.prowId=PoItemHdr.POID where VPoMrpRef.VpoItemDtlID=VPODtl.pRowID and Upper(PoHdr.buyerPoNO) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 21 ' Customer Ref No
                        strSql &= "  and  Upper(PoItemHdr.CustomerItemRef) like Upper('%" & Trim(arrParamString(46)) & "%')"
                        'strSql &= " and (Select Count(VPoMrpRef.VpoItemDtlID) from  VPoMrpRef " & _
                        '  " Inner Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                        '  " Inner Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                        '  " Inner Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                        '  " Inner Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                        '  " where VPoMrpRef.VpoItemDtlID=VPODtl.pRowID and  Upper(PoItemHdr.CustomerItemRef) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 31 ' Customer Item Descr
                        strSql &= " and  Upper(ItemMst.ItemDescr) like Upper('%" & Trim(arrParamString(46)) & "%')"
                        'strSql &= " and (Select Count(VPoMrpRef.VpoItemDtlID) from  VPoMrpRef " & _
                        ' " Inner Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                        ' " Inner Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                        ' " Inner Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                        ' " Inner Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                        ' " Inner Join ItemMst on ItemMst.pRowId=PoItemdtl.ItemID " & _
                        ' " where VPoMrpRef.VpoItemDtlID=VPODtl.pRowID and  Upper(ItemMst.ItemDescr) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 32 ' MRP Ref no
                        strSql &= " and dbo.RemoveZero(PoMrpHdr.pRowID,3) like '%" & Replace(FrontObject.removeZeros(Trim(arrParamString(46)), 3), "'", "''") & "%' "
                End Select
                ElseIf strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                Select Case Val(arrParamString(30))
                    Case 11 'Buyer Po No
                        strSql &= "   and Upper(PoHdr.buyerPoNO) like Upper('%" & Trim(arrParamString(46)) & "%')"
                        'strSql &= " and (Select Count(VPoMrpRef.VpoItemDtlID) from  VPoMrpRef " & _
                        '  " Inner Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                        '  " Inner Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                        '  " Inner Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                        '  " Inner Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                        '  " Inner Join PoHdr on PoHdr.prowId=PoItemHdr.POID where VPOMRPRef.pRowID=VOut.VPOMrpRefID and Upper(PoHdr.buyerPoNO) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 21 ' Customer Ref No
                        strSql &= "Upper(PoItemHdr.CustomerItemRef) like Upper('%" & Trim(arrParamString(46)) & "%')"
                        'strSql &= " and (Select Count(VPoMrpRef.VpoItemDtlID) from  VPoMrpRef " & _
                        '   " Inner Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                        '   " Inner Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                        '   " Inner Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                        '   " Inner Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                        '   " where VPOMRPRef.pRowID=VOut.VPOMrpRefID and  Upper(PoItemHdr.CustomerItemRef) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 31 ' Customer Item Descr
                        strSql &= "and  Upper(ItemMst.ItemDescr) like Upper('%" & Trim(arrParamString(46)) & "%')"
                        'strSql &= " and (Select Count(VPoMrpRef.VpoItemDtlID) from  VPoMrpRef " & _
                        '  " Inner Join PoMrpCostSheet on PoMrpCostSheet.pRowId=VPoMrpRef.MRPCostSheetId " & _
                        '  " Inner Join PoMrpHdr on PoMrpHdr.pRowID=PoMrpCostSheet.PoMrpHdrId " & _
                        '  " Inner Join poitemDtl on PoItemdtl.pRowId=PoMrpHdr.PoItemDtlId " & _
                        '  " Inner Join PoItemHdr On PoitemHdr.pRowID=PoitemDtl.PoItemHdrId " & _
                        '  " Inner Join ItemMst on ItemMst.pRowId=PoItemdtl.ItemID " & _
                        '  " where VPOMRPRef.pRowID=VOut.VPOMrpRefID and  Upper(ItemMst.ItemDescr) like Upper('%" & Trim(arrParamString(46)) & "%'))>0 "
                    Case 32 ' MRP Ref no
                        strSql &= " and dbo.RemoveZero(PoMrpHdr.pRowID,3) like '%" & Replace(FrontObject.removeZeros(Trim(arrParamString(46)), 3), "'", "''") & "%' "
                End Select
                End If

                '---------------------------------------------------------------------------------------------------------------------------------
                ' -- Period ----------------------------------------------
                Select Case Val(arrParamString(24))
                    Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Delivery Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 1, "VPODate", "DelvDate")))
                        strSql &= " And VPO." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, VPO." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End Select
                ' --------------------------------------------------------
                ' -- Status ----------------------------------------------            
                If Trim(arrParamString(26)) = "99" Or Trim(arrParamString(26)) = "1" Or Trim(arrParamString(26)) = "2" Or Trim(arrParamString(26)) = "0" Or Trim(arrParamString(26)) = "3" Or Trim(arrParamString(26)) = "4" Or Trim(arrParamString(26)) = "5" Or Trim(arrParamString(26)) = "6" Or Trim(arrParamString(26)) = "7" Then
                    strSql &= ""
                Else
                    strSql &= " And VPO.Status = '" & Trim(arrParamString(26)) & "' "
                End If
                ' --------------------------------------------------------
                ' -- Financial Year --------------------------------------
                If Trim(arrParamString(27)) <> "" Then strSql &= " And dbo.GetFiscalYear(ISNULL(VPO.VPODate,VPO.recDt)) = '" & Trim(arrParamString(27)) & "' "
                ' --------------------------------------------------------
                ' -- Material --------------------------------------------
                If Trim(arrParamString(60)) <> "" Then strSql &= " And VPODtl.ItemID = '" & Replace(Trim(arrParamString(60)), "'", "''") & "' "
                '---------------------------------------------------------
                ' -- Selection Criteria ----------------------------------
                strSql &= FrontObject.GetMultiSelectionHelp("VPO.VendorID", Trim(arrParamString(82)))
                strSql &= FrontObject.GetMultiSelectionHelp(" mm.ItemTypeID  ", Trim(arrParamString(83)))
                strSql &= FrontObject.GetMultiSelectionHelp(" mm.CategoryID  ", Trim(arrParamString(84)))

                If (InStr("_01_11_31_", "_" & strVPOTypeID & "_")) Then ' Currency
                    strSql &= FrontObject.GetMultiSelectionHelp("GenC.pGenRowID", Trim(arrParamString(85)))
                End If
                If (InStr("_31_36_", "_" & strVPOTypeID & "_")) Then ' Production Activity
                    strSql &= FrontObject.GetMultiSelectionHelp("gdPActivity.pGenRowID", Trim(arrParamString(86)))
                End If
        End If

        strSql &= " ) As CompleteVPO Where 1=1 "
        If Val(arrParamString(28)) = 1 Then strSql &= " and Bill_Date is not null "

        ' -- Checking Complete VPO Status ( If 1 - Material Partially Received/Issued, 2 - Material Not Received/Issued, 0 - Material Fully Received/Issued ) ----------------------
        If Trim(arrParamString(26)) = "0" Or Trim(arrParamString(26)) = "1" Or Trim(arrParamString(26)) = "2" Or Trim(arrParamString(26)) = "3" Or Trim(arrParamString(26)) = "4" Or Trim(arrParamString(26)) = "5" Then
            strSql &= " and  CompleteVPO.CompleteStatus = " & Val(intNewStatus) & " And VStatus='" & VStatus & "' "
        ElseIf Trim(arrParamString(26)) = "6" Then
            strSql &= " and CompleteVPO.Price_Per_Unit > ISNULL(CompleteVPO.MRPRate,0) And ISNULL(CompleteVPO.MRPRate,0) > 0 "
        ElseIf Trim(arrParamString(26)) = "7" Then
            If InStr("_01_11_", strVPOTypeID) Then strSql &= " and CompleteVPO.Order_Quantity > ISNULL(CompleteVPO.MRPQty,0) And ISNULL(CompleteVPO.MRPQty,0) > 0 "
        End If
        '-- End ( Checking Complete VPO Status )----------------------------

        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ====================================================================
        ds = CommonFxn.GetData(strSql)
        For i = 0 To ds.Tables(0).Rows.Count - 1
            ds.Tables(0).Rows(i).Item("Process_Activity") = getProcesses(ds.Tables(0).Rows(i).Item("_H_DtlID"))
        Next
        VPOListing = ds.Tables(0)

    End Function

    Private Function getProcesses(ByVal itemID As String) As String
        Dim sQuery, sProcesses As String
        Dim ds As DataSet
        sQuery = "Select ISNULL(gdProc.MainDescr,'') As Process From VPOItemProcess pro Join VPOItemDtl dtl On dtl.pRowID = pro.VPOItemdtlID" & _
            " Left Join GenMst gdProc On gdProc.pGenRowID = pro.ProcessID And gdProc.GenID = '045' And numVal3 = 8 " & _
            " Where dtl.pRowID = '" & itemID & "' "
        ds = CommonFxn.GetData(sQuery)
        For i = 0 To ds.Tables(0).Rows.Count - 1
            sProcesses &= IIf(Trim(sProcesses) <> "", ", ", "") & ds.Tables(0).Rows(i).Item("Process")
        Next
        getProcesses = sProcesses
    End Function
#End Region

#Region " Generate - VPO Invoice Listing"
    Public Function VPOInvoiceListing() As DataTable
        Dim strSql, strValue, strCols As String
        Dim dsTemp As DataSet

        strSql = " Select Distinct pGenRowID From GenMst Where GenID = '115' And recEnable = 1"
        dsTemp = CommonFxn.GetData(strSql)

        If Not dsTemp Is Nothing And dsTemp.Tables.Count > 0 Then
            For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                strCols &= ", TaxRate_" & Trim(dsTemp.Tables(0).Rows(i).Item("pGenRowID")) & " = ISNULL((Select tx.TaxFormulaValue From VPOInvoiceTaxDtl tx Where tx.InvoiceHdrID = InvHdr.pRowID And tx.TaxHeadID = '" & Trim(dsTemp.Tables(0).Rows(i).Item("pGenRowID")) & "' And tx.recEnable = 1),0), "
                strCols &= "TaxAmt_" & Trim(dsTemp.Tables(0).Rows(i).Item("pGenRowID")) & " = ISNULL((Select tx.TaxCalculateValue From VPOInvoiceTaxDtl tx Where tx.InvoiceHdrID = InvHdr.pRowID And tx.TaxHeadID = '" & Trim(dsTemp.Tables(0).Rows(i).Item("pGenRowID")) & "' And tx.recEnable = 1),0) "
            Next
        End If

        strSql = " Select ISNULL(InvHdr.pRowID,'') As _H_InvID, ISNULL(InvHdr.InvoiceNo,'') As InvoiceNo, ISNULL(vwInv.TotalAmt,0) As OrderValue, " & _
            " ISNULL(InvHdr.InvoiceDate,'') As InvoiceDate, ISNULL(InvHdr.OrderType,'') As InvOrdeType, " & _
            " ISNULL((Case ISNULL(InvHdr.OrderType,'') When '01' Then 'Supplier Purchase Order' When '11' Then 'Process Order' When '31' Then 'JobWorker Order' When '36' " & _
            "           Then 'Internal Jobworker Order' When '' Then 'General Invoice' When '41' Then 'Vendor Invoice' End),'') As OrderType, " & _
            " AssociateName = Case ISNULL(InvHdr.OrderType,'') When '' Then ISNULL(InvHdr.InvoiceDescription,'') Else ISNULL(AssH.DisplayName,'-') End, ISNULL(InvHdr.Status,'') As InvoiceStatus, ISNULL(InvHdr.OrderType,'') As OrderType, " & _
            " ISNULL(gdDelvPlace.MainDescr,'') As Del_Place, VPO.DelvDate as Delivery_Date, ISNULL(AssH.TIN,'') As TIN, " & _
            " TaxPercent = ISNULL((Select Sum(TaxFormulaValue) From VPOInvoiceTaxDtl tx Inner Join GenMst g On g.pGenRowID = tx.TaxHeadID And g.GenID = '115' And g.recEnable = 1 Where tx.InvoiceHdrID = InvHdr.pRowID And tx.recEnable = 1),0), " & _
            " TaxValue = ISNULL((Select Sum(TaxCalculateValue) From VPOInvoiceTaxDtl tx Inner Join GenMst g On g.pGenRowID = tx.TaxHeadID And g.GenID = '115' And g.recEnable = 1 Where tx.InvoiceHdrID = InvHdr.pRowID And tx.recEnable = 1),0), " & _
            " ISNULL(vwInv.ItemDescr,'') As ItemDescr, vwInv.InvoiceQty, ISNULL(vwInv.IIVPONo,'') As IIVPONo, " & _
            " VPO.VPODate, ISNULL(vwInv.InvoiceQty,0) As InvoiceQty, ISNULL(vwInv.Unit,'') As Unit " & _
            "" & strCols & _
            " From VPOInvoiceHdr InvHdr " & _
            " INNER JOIN vwVPOInvoiceDetail vwInv On vwInv.InvoiceHdrID = InvHdr.pRowID And vwInv.VPOTypeID = InvHdr.OrderType " & _
            " LEFT JOIN VPOHdr VPO On VPO.pRowID = vwInv.VPOHdrID " & _
            " LEFT JOIN GenMst gdDelvPlace On gdDelvPlace.pGenRowID = VPO.DelvPlace And gdDelvPlace.GenID = '445' " & _
            " /*LEFT JOIN VPOInvoiceTaxDtl tx On tx.InvoiceHdrID = InvHdr.pRowID*/ " & _
            " LEFT JOIN AssoHeader AssH On AssH.pRowID = InvHdr.VendorID " & _
            " WHERE InvHdr.recEnable=1 "


        ' == Advance Search Start=======================================================

        'AssoType/AssoName Start
        If Trim(arrParamString(25)) <> "" AndAlso Trim(arrParamString(25)) <> "00" Then
            strSql &= " And InvHdr.OrderType = '" & Trim(arrParamString(25)) & "' "
        ElseIf Trim(arrParamString(25)) <> "" AndAlso Trim(arrParamString(25)) = "00" Then
            strSql &= " And InvHdr.AssoType = '" & Trim(arrParamString(25)) & "' "
        Else
            strSql &= ""
        End If
        'AssoType/AssoName End

        'Period Start
        If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99    ' 1 - Invoice Date; 2 - PO Order Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 1, "InvoiceDate", IIf(Val(arrParamString(24)) = 2, "VPODate", IIf(Val(arrParamString(24)) = 98, "recDt", "recAddDt")))
                    strSql &= " And " & IIf(Val(arrParamString(24)) = 2, "VPO.", "InvHdr.") & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                       " And DateAdd(d, -1," & IIf(Val(arrParamString(24)) = 2, "VPO.", "InvHdr.") & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            End Select
        End If
        'Period End

        ' -- Invoice Status -------------------------------------------
        If Val(arrParamString(26)) > 0 Then
            Select Case Val(arrParamString(26))
                Case 8                      '00 -Open
                    strSql &= " And Convert(int,InvHdr.Status) in (0,20,70)  "
                Case 10                      '10 - Pending to Approve
                    strSql &= " And Convert(int,InvHdr.Status) in (0,20)  "
                Case 70                      '10 - Pending to Approve
                    strSql &= " And Convert(int,InvHdr.Status) in (70)  "
                Case 20                     ' 20 - Hold
                    strSql &= " And (InvHdr.Status = '20' Or Convert(int,InvHdr.Status) in (0,20,70)) "
                Case 50                     ' 50 - Cancelled
                    strSql &= " And InvHdr.Status = '50' "
                Case 65                     ' 65 - Closed
                    strSql &= " And InvHdr.Status = '65' "
                Case 80                     ' 80 - Approved but not paid
                    strSql &= " And InvHdr.Status = '70' And InvHdr.pRowID not in (Select InvoiceHdrID From PaymentDetails where InvoiceHdrID = InvHdr.pRowID) "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            'strSql &= " ) "
        End If
        ' -- End - PO Status -------------------------------------

        ' -- PO Status -------------------------------------------
        If Val(arrParamString(27)) > 0 Then
            strSql &= " And InvHdr.pRowID in (Select InvDtl.InvoiceHdrID From VPOInvoicePoDtl InvDtl " & _
                      " Inner Join VPOHdr On VPOHdr.pRowID = InvDtl.ItemID " & _
                      " Where InvDtl.InvoiceHdrID = InvHdr.pRowID "
            Select Case Val(arrParamString(27))
                Case 8                      '00 -Open
                    strSql &= " And Convert(int,VPOHdr.Status) in (0,20,70)  "
                Case 10                      '10 - Pending to Approve
                    strSql &= " And Convert(int,VPOHdr.Status) in (0,20)  "
                Case 70                      '10 - Pending to Approve
                    strSql &= " And Convert(int,VPOHdr.Status) in (70)  "
                Case 20                     ' 20 - Hold
                    strSql &= " And (VPOHdr.Status = '20' Or Convert(int,VPOHdr.Status) in (0,20,70)) "
                Case 50                     ' 50 - Cancelled
                    strSql &= " And VPOHdr.Status = '50' "
                Case 65                     ' 65 - Closed
                    strSql &= " And VPOHdr.Status = '65' "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            strSql &= " ) "
        End If
        ' -- End - PO Status -------------------------------------

        ' -- Items in Invoice ------------------------------------
        If Val(arrParamString(31)) > 0 Then
            strSql &= " And InvHdr.pRowID " & IIf(Val(arrParamString(31)) = 2, "not in", "in") & " " & _
                      " ( Select InvDtl.InvoiceHdrID From VPOInvoicePoDtl InvDtl " & _
                      " Where InvDtl.InvoiceHdrID = InvHdr.pRowID ) "
        End If
        ' -- End - Items -----------------------------------------

        ' -- Search (PO No And Item No) ----------------------------------------------
        strValue = Trim(arrParamString(46))
        If Trim(strValue) <> "" Then
            Select Case Val(arrParamString(30))
                Case 0                          ' Invoice
                    strSql &= " And (InvHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or InvHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or ISNULL(InvHdr.InvoiceNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(VPO.IIVPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "
                Case 1                         ' Purchase Order
                    strSql &= " And (VPO.IIVPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or VPO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or VPO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "       ) "
                Case 2                         ' Item
                    strSql &= " And InvHdr.pRowID in (Select InvPODtl.InvoiceHdrID From VPOInvoicePODtl InvPODtl " & _
                        " Inner Join VPOInvoiceHdr InvHdr On InvHdr.pRowID = InvPODtl.InvoiceHdrID " & _
                        " Left Join VPOHDR VPO on VPO.pRowID = InvHdr.VPOID " & _
                        " Inner Join vwMaterialMst MM On MM.pRowID = InvPODtl.ItemID  " & _
                        " Where InvPODtl.InvoiceHdrID = InvHdr.pRowID " & _
                        "       And (MM.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or MM.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "           Or MM.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           ) " & _
                        "       ) "
            End Select
        End If
        ' -- End Search ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        If Trim(arrParamString(82)) <> "" Then strSql &= " And VPO.VPOTypeID = '01' " & FrontObject.GetMultiSelectionHelp("VPO.VendorID", Trim(arrParamString(82)))
        If Trim(arrParamString(83)) <> "" Then strSql &= " And VPO.VPOTypeID = '11' " & FrontObject.GetMultiSelectionHelp("VPO.VendorID", Trim(arrParamString(83)))
        If Trim(arrParamString(84)) <> "" Then strSql &= " And VPO.VPOTypeID = '31' " & FrontObject.GetMultiSelectionHelp("VPO.VendorID", Trim(arrParamString(84)))
        If Trim(arrParamString(85)) <> "" Then strSql &= " And VPO.VPOTypeID = '36' " & FrontObject.GetMultiSelectionHelp("VPO.VendorID", Trim(arrParamString(85)))

        '' == Advance Search End=========================================================

        Dim ds As DataSet
        ds = CommonFxn.GetData(strSql)
        VPOInvoiceListing = ds.Tables(0)

    End Function
#End Region

#Region " Item Enquiry Listing"
    Public Function VendorEnquiryListing() As DataTable
        Dim strSql, strValue, strCols As String
        ' --- Load User List ----------------------------------------------
        strSql = " Select e.pRowID, Case e.Status When 0 Then 'Open' When 70 Then 'Approved' When 50 Then 'Cancelled' Else '' End As Status," & vbNewLine & _
            " e.recAddDt, e.EnqNo, r.ReqNo, r.Remarks, e.EnqDate, ISNULL(itm.ItemDescr,mat.Level1) As ItemDescr, " & vbNewLine & _
            " Case dtl.Type When 'I' Then 'Yes' Else 'No' End As IsItem, ISNULL(dtl.Qty,0) As Qty, ISNULL(dtl.Material,'') As Material, " & vbNewLine & _
            " ISNULL(dtl.Size,'') As Size, ISNULL(dtl.Color,'') As Color " & vbNewLine & _
            " From ReqEnquiryHdr e " & vbNewLine & _
            " Left Join RequisitionHdr r On r.pRowID = e.RequisitionHdrID " & vbNewLine & _
            " Left Join ReqEnqDtl dtl On dtl.ReqEnqHdrID = e.pRowID " & vbNewLine & _
            " Left Join ItemMst itm On itm.pRowID = dtl.ItemID And dtl.Type = 'I' " & vbNewLine & _
            " Left Join MaterialMst mat On mat.pRowID = dtl.ItemID And dtl.Type = 'M' " & vbNewLine & _
            " Where 1=1 "

        ' --- Status ----------------------------------------------------
        Select Case Val(arrParamString(26))
            Case 99             ' All
                ' DO Nothing            
            Case Else
                If Trim(arrParamString(26)) <> "" Then strSql &= " And e.Status = " & Val(arrParamString(26)) & " "
        End Select

        ' --- Search -------------------------------------------------------
        strValue = Trim(arrParamString(46))
        If Trim(strValue) <> "" Then
            If Trim(strValue) <> "" Then
                strSql &= " And (1=2 "
                If Val(arrParamString(30)) = 11 OrElse Val(arrParamString(30)) = 0 Then
                    strSql &= " Or " & _
                    "   ISNULL(e.EnqNo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' "
                End If
                If Val(arrParamString(30)) = 21 OrElse Val(arrParamString(30)) = 0 Then
                    strSql &= " Or " & _
                    "   ISNULL(r.ReqNo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' "
                End If
                strSql &= ") "
            End If
        End If

        ' --- Period -------------------------------------------------------
        If (Val(arrParamString(24)) = 99) Then
            strSql &= " And e.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                " And DateAdd(d, -1, e.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "
        End If
        ' -----------------------------------------------------------------
        strSql &= " Order By e.pRowID desc"

        Dim ds As DataSet
        ds = CommonFxn.GetData(strSql)
        VendorEnquiryListing = ds.Tables(0)
    End Function
#End Region

#Region " Vendor Quotation Listing"
    Public Function VendorQuotationListing() As DataTable
        Dim strQrys, strValue, strCols As String
        ' --- Load User List ----------------------------------------------
        strQrys = " Select q.pRowID, q.EnqHdrID, e.EnqNo, q.VendorID, ven.Name As Vendor, q.SentDate As QuotationDt, q.ItemID, itm.ItemDescr, " & vbNewLine & _
            " q.Price, q.Remark, q.Size, q.Material, q.Color, q.ValidTill, q.recAddDt " & vbNewLine & _
            " into #tmpVendorQuotation " & vbNewLine & _
            " From VendorQuotation q " & vbNewLine & _
            " Left Join ItemMst itm On itm.pRowID = q.ItemID " & vbNewLine & _
            " Left Join AssoHeader ven On ven.pRowID = q.VendorID " & vbNewLine & _
            " Left Join ReqEnquiryHdr e On e.pRowID = q.EnqHdrID " & vbNewLine & _
            "" & _
            " Where 1=1 " & vbNewLine

        '' --- Status ----------------------------------------------------
        'Select Case Val(arrParamString(26))
        '    Case 99             ' All
        '        ' DO Nothing            
        '    Case Else
        '        If Trim(arrParamString(26)) <> "" Then strQrys &= " And r.Status = " & Val(arrParamString(26)) & " "
        'End Select

        ' --- Search -------------------------------------------------------
        strValue = Trim(arrParamString(46))
        If Trim(strValue) <> "" Then
            strQrys &= " And (1=2 "
            If Val(arrParamString(30)) = 11 OrElse Val(arrParamString(30)) = 0 Then
                strQrys &= " Or  " & _
                "   ISNULL(q.pRowID,'') like '" & Replace(Trim(strValue), "'", "''") & "%' "
            End If
            If Val(arrParamString(30)) = 21 OrElse Val(arrParamString(30)) = 0 Then
                strQrys &= " Or " & _
                "   ISNULL(e.EnqNo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' "
            End If
            If Val(arrParamString(30)) = 31 OrElse Val(arrParamString(30)) = 0 Then
                strQrys &= " Or " & _
                "   ISNULL(itm.ItemDescr,'') like '" & Replace(Trim(strValue), "'", "''") & "%' "
            End If
            strQrys &= ")"
        End If

        ' --- Period -------------------------------------------------------
        If (Val(arrParamString(24)) = 99) Then
            strQrys &= " And q.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                " And DateAdd(d, -1, q.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "
        End If
        strQrys &= " Order By q.pRowID desc"

        Dim ds As DataSet
        ds = CommonFxn.GetData(strQrys)
        VendorQuotationListing = ds.Tables(0)
    End Function
#End Region
End Class
